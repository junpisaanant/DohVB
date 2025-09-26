VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF304"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF304"
Private Const REPORT_NAME As String = "รายการรับ-จ่ายน้ำมันหล่อลื่น"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date
Private mCArrReportN As CGrdArray
Private mCArrReportP As CGrdArray
Private mCArrReportM As CGrdArray
Private mCArrReportPetrol As CGrdArray

Private mServiceTypeDesc As String
Private mCol() As Long
Private Const MAX_PETROL = 17 ' edited
Private mblPrintLeftLine As Boolean
Private mStartYofHeader As Double 'Y position begin of header
Private mStartYofHeader2 As Double 'Y position begin of header
Private mLastYofPage As Double 'Y position after print record each page
Private mStartYofPageNo As Double 'Y position of page no

Private mStartPetrol As Long
Private mMaxPetrol As Long
Private mStartPosArrayM As Long
Private mTmpStartPosArrayM As Long
Private mFlagNextPageWithCompletePetrol As Boolean

'/* Variable for service E3_FormEMSF304 return */

Private mPETROL_CONTROL_ID As String
Private mORG_CODE_SCODE As String
Private mOrg_Name As String
Private mYEAR_MONTH As String
Private mDOC_DATE As String
Private mSERVICE_TYPE As String
Private mDOH_ID_CAR As String
Private mDOH_NO_CAR As String
Private mSERVICE_NAME1 As String
Private mSERVICE_NAME2 As String
Private mSERVICE_NAME3 As String
Private mSERVICE_BOSS_NAME As String
Private mSERVICE_BOSS_DATE As String
Private mDOC_STATUS As String

Private Const CONST_N_COLCOUNT = 9
Private Const CONST_N_PETROL_GRADE_ID = 0
Private Const CONST_N_PETROL_GRADE_CODE = 1
Private Const CONST_N_PETROL_GRADE_DESC = 2
Private Const CONST_N_P_QUANTITY = 3
Private Const CONST_N_R_QUANTITY = 4
Private Const CONST_N_SUM_PAY_QUANTITY = 5
Private Const CONST_N_SUM_BALANCE = 6
Private Const CONST_N_UNIT_NAME = 7
Private Const CONST_N_GROUP_SHORT_NAME = 8

Private Const CONST_M_COLCOUNT = 7
Private Const CONST_M_PETROL_REQUEST_ID = 0
Private Const CONST_M_UPDATE_STOCK_DATETIME = 1
Private Const CONST_M_DOH_NO = 2
Private Const CONST_M_METER_T = 3
Private Const CONST_M_METER_D = 4
Private Const CONST_M_SERVICE_CODE = 5
Private Const CONST_M_PAY_DATE = 6

Private Const CONST_P_COLCOUNT = 3
Private Const CONST_P_PETROL_REQUEST_ID = 0
Private Const CONST_P_PETROL_GRADE_ID = 1
Private Const CONST_P_SUM_PAY_QUANTITY = 2

'/* Variable for service E3_LstPetrolGrade return */

Private Const CONST_PETROL_COLCOUNT = 10
Private Const CONST_PETROL_GRADE_ID = 0
Private Const CONST_PETROL_GRADE_CODE = 1

Private Const CONST_PETROL_P_QUANTITY = 2       'เก็บค่า P_QUANTITY ของ N  ที่ PETROL_GRADE_ID ตรงกับ Header
Private Const CONST_PETROL_R_QUANTITY = 3       'เก็บค่า R_QUANTITY ของ N  ที่ PETROL_GRADE_ID ตรงกับ Header
Private Const CONST_PETROL_SUM_PAY_QUANTITY = 4 'เก็บค่า SUM_PAY_QUANTITY ของ N  ที่ PETROL_GRADE_ID ตรงกับ Header
Private Const CONST_PETROL_SUM_BALANCE = 5      'เก็บค่า SUM_BALANCE ของ N  ที่ PETROL_GRADE_ID ตรงกับ Header
Private Const CONST_PETROL_UNIT_NAME = 6
Private Const CONST_PETROL_GROUP_SHORT_NAME = 7
Private Const CONST_PETROL_API_CODE = 8
Private Const CONST_PETROL_SAE_CODE = 9

Private Const CONST_CUSTOM_MARGIN_LEFT = 300
Private Const CONST_CUSTOM_MARGIN_RIGHT = 300



Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   mdteNow = Now
   
   Set mCArrReportM = New CGrdArray
   Set mCArrReportN = New CGrdArray
   Set mCArrReportP = New CGrdArray
   Set mCArrReportPetrol = New CGrdArray
   
   mCArrReportM.init (CONST_M_COLCOUNT)
   mCArrReportN.init (CONST_N_COLCOUNT)
   mCArrReportP.init (CONST_P_COLCOUNT)
   mCArrReportPetrol.init (CONST_PETROL_COLCOUNT)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Set mCArrReportM = Nothing
   Set mCArrReportN = Nothing
   Set mCArrReportP = Nothing
   Set mCArrReportPetrol = Nothing
   Exit Sub
   
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub


Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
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
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pDataN(0 To CONST_N_COLCOUNT - 1) As String
   Dim pDataM(0 To CONST_M_COLCOUNT - 1) As String
   Dim pDataP(0 To CONST_P_COLCOUNT - 1) As String
   Dim pData() As String

   Dim strStatus As String
   Dim strMeterT As String
   Dim strMeterD As String
   Dim i As Long
   Dim rowN As Long
   Dim lngRow As Long
   Dim lngRecordCount As Long
   
   Dim cls As clsPipeData

   GetData = False

   strServiceName = "E3_FormEMSF304"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mParam("PETROL_CONTROL_ID")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, lngSout, , , True) Then GoTo BEFORE_EXIT
   
   'Get Report Header
   mPETROL_CONTROL_ID = SASDGetValue(gSASc, lngSout, "PETROL_CONTROL_ID")
   mYEAR_MONTH = YearMonth(SASDGetValue(gSASc, lngSout, "YEAR_MONTH"))
   mDOC_DATE = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"))
   mSERVICE_TYPE = SASDGetValue(gSASc, lngSout, "SERVICE_TYPE")
   mDOH_ID_CAR = SASDGetValue(gSASc, lngSout, "DOH_ID_CAR")
   mDOH_NO_CAR = SASDGetValue(gSASc, lngSout, "DOH_NO_CAR")
   If Len(mDOH_NO_CAR) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
      mDOH_NO_CAR = FormatMask(mDOH_NO_CAR, gConstMachineMask8)
   Else
      mDOH_NO_CAR = FormatMask(mDOH_NO_CAR, gConstMachineMask9)
   End If
   If mDOH_NO_CAR = gConstMachineFormat8 Or mDOH_NO_CAR = gConstMachineFormat9 Then mDOH_NO_CAR = ""
   mSERVICE_NAME1 = SASDGetValue(gSASc, lngSout, "SERVICE_NAME1")
   mSERVICE_NAME2 = SASDGetValue(gSASc, lngSout, "SERVICE_NAME2")
   mSERVICE_NAME3 = SASDGetValue(gSASc, lngSout, "SERVICE_NAME3")
   mServiceTypeDesc = GetServiceTypeDesc2(mSERVICE_TYPE)
   
   mORG_CODE_SCODE = Format_OrgAddress(SASDGetValue(gSASc, lngSout, "ORG_CODE_SCODE"))
   mOrg_Name = SASDGetValue(gSASc, lngSout, "ORG_NAME")
   
   mSERVICE_BOSS_NAME = SASDGetValue(gSASc, lngSout, "SERVICE_BOSS_NAME")
   mSERVICE_BOSS_DATE = UserDateToThai(SASDGetValue(gSASc, lngSout, "SERVICE_BOSS_DATE"))
   mDOC_STATUS = SASDGetValue(gSASc, lngSout, "DOC_STATUS")

   'Get Report Detail
   lngRecordCount = Val(gSASc.SASDGetValue(lngSout, "ROW_COUNT_N"))
   For i = 1 To lngRecordCount

      lngRow = i - 1

      pDataN(CONST_N_PETROL_GRADE_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_ID_N", lngRow)
      pDataN(CONST_N_PETROL_GRADE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_CODE", lngRow)
      pDataN(CONST_N_PETROL_GRADE_DESC) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_DESC", lngRow)
      pDataN(CONST_N_P_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "P_QUANTITY", lngRow))
      pDataN(CONST_N_R_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "R_QUANTITY", lngRow))
      pDataN(CONST_N_SUM_PAY_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "SUM_PAY_QUANTITY_N", lngRow))
      pDataN(CONST_N_SUM_BALANCE) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "SUM_BALANCE", lngRow))
      pDataN(CONST_N_UNIT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_NAME", lngRow)
      pDataN(CONST_N_GROUP_SHORT_NAME) = SASDGetValue_Array(gSASc, lngSout, "GROUP_SHORT_NAME", lngRow)
   
      If Not mCArrReportN.Add(pDataN) Then GoTo BEFORE_EXIT
      
   Next i


   lngRecordCount = Val(gSASc.SASDGetValue(lngSout, "ROW_COUNT_M"))
   For i = 1 To lngRecordCount

      lngRow = i - 1
   
      pDataM(CONST_M_PETROL_REQUEST_ID) = SASDGetValue_Array(gSASc, lngSout, "DOC_ID_M", lngRow)
      If IsNumeric(Trim$(SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow))) Then
         pDataM(CONST_M_DOH_NO) = Format_Machine(SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow))
      Else
         pDataM(CONST_M_DOH_NO) = SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow)
      End If
      'pDataM(CONST_M_UPDATE_STOCK_DATETIME) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "UPDATE_STOCK_DATETIME", lngRow))
      If Len(SASDGetValue_Array(gSASc, lngSout, "PAY_DATE", lngRow)) > 0 Then
         pDataM(CONST_M_UPDATE_STOCK_DATETIME) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "PAY_DATE", lngRow))
      Else
         pDataM(CONST_M_UPDATE_STOCK_DATETIME) = ""
      End If
      
      pDataM(CONST_M_METER_T) = SASDGetValue_Array(gSASc, lngSout, "METER_T", lngRow)
      pDataM(CONST_M_METER_D) = SASDGetValue_Array(gSASc, lngSout, "METER_D", lngRow)
      pDataM(CONST_M_SERVICE_CODE) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_CODE", lngRow)

      If pDataM(CONST_M_DOH_NO) = gConstMachineFormat8 Or pDataM(CONST_M_DOH_NO) = gConstMachineFormat9 Then pDataM(CONST_M_DOH_NO) = ""
      
      If Not mCArrReportM.Add(pDataM) Then GoTo BEFORE_EXIT
      
   Next i


   lngRecordCount = Val(gSASc.SASDGetValue(lngSout, "ROW_COUNT_P"))
   For i = 1 To lngRecordCount

      lngRow = i - 1
      pDataP(CONST_P_PETROL_REQUEST_ID) = SASDGetValue_Array(gSASc, lngSout, "DOC_ID_P", lngRow)
      pDataP(CONST_P_PETROL_GRADE_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_ID_P", lngRow)
      pDataP(CONST_P_SUM_PAY_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "SUM_PAY_QUANTITY_P", lngRow))
      
      If Not mCArrReportP.Add(pDataP) Then GoTo BEFORE_EXIT
      
   Next i


   strServiceName = "E3_LstPetrolGrade"
         
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_List(gSASc, lngSout, , , True) Then GoTo BEFORE_EXIT

   ReDim pData(CONST_PETROL_COLCOUNT - 1) As String
   Set cls = New clsPipeData
   
   lngRecordCount = Val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   With cls
      If Not .init(gSASc, ColumnPipe, lngRecordCount, CONST_PETROL_COLCOUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_PETROL_GRADE_ID, "PETROL_GRADE_ID")
      Call .SetValue(CONST_PETROL_GRADE_CODE, "PETROL_GRADE_CODE")
      Call .SetValue(CONST_PETROL_UNIT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_PETROL_API_CODE, "API_CODE")
      Call .SetValue(CONST_PETROL_SAE_CODE, "SAE_CODE")
      
      For i = 1 To lngRecordCount
         pData(CONST_PETROL_GRADE_ID) = .GetValue(CONST_PETROL_GRADE_ID)
         pData(CONST_PETROL_GRADE_CODE) = .GetValue(CONST_PETROL_GRADE_CODE)
         pData(CONST_PETROL_UNIT_NAME) = .GetValue(CONST_PETROL_UNIT_NAME)
         pData(CONST_PETROL_API_CODE) = .GetValue(CONST_PETROL_API_CODE)
         pData(CONST_PETROL_SAE_CODE) = .GetValue(CONST_PETROL_SAE_CODE)
         
'         mCArrReportPetrol.Add (pData)
         For rowN = 1 To mCArrReportN.ItemCount
            If pData(CONST_PETROL_GRADE_ID) = mCArrReportN(rowN, CONST_N_PETROL_GRADE_ID) Then
               If mCArrReportN(rowN, CONST_N_R_QUANTITY) <> "" Then
                  pData(CONST_PETROL_GROUP_SHORT_NAME) = mCArrReportN(rowN, CONST_N_GROUP_SHORT_NAME)
                  If Not mCArrReportPetrol.Add(pData) Then
                     GoTo BEFORE_EXIT
                  End If
               End If
               Exit For
            End If
         Next rowN
      Next i
      
   End With

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function FindQuantityOfEachPetrolRequestID(rowM As Long, rowPetrol As Long) As String
On Error GoTo ErrHandle
Dim rowP As Long

   FindQuantityOfEachPetrolRequestID = ""


   For rowP = 1 To mCArrReportP.ItemCount
   
      If mCArrReportP(rowP, CONST_P_PETROL_GRADE_ID) = mCArrReportPetrol(rowPetrol, CONST_PETROL_GRADE_ID) And _
         mCArrReportP(rowP, CONST_P_PETROL_REQUEST_ID) = mCArrReportM(rowM, CONST_M_PETROL_REQUEST_ID) Then
         
         FindQuantityOfEachPetrolRequestID = Format_PetrolQuantity(mCArrReportP(rowP, CONST_P_SUM_PAY_QUANTITY))
         GoTo BEFORE_EXIT
      End If
   
   Next rowP


BEFORE_EXIT:
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindQuantityOfEachPetrolRequestID")
   err.Raise gErrhandler.LastErrNo, "FindQuantityOfEachPetrolRequestID", gErrhandler.LastErrMsg
End Function


Private Sub FindQuantityOfEachPetrolGradeID()
On Error GoTo ErrHandle
Dim i As Long
Dim rowN As Long


   For i = 1 To mCArrReportPetrol.ItemCount
      For rowN = 1 To mCArrReportN.ItemCount
         If mCArrReportPetrol(i, CONST_PETROL_GRADE_ID) = mCArrReportN(rowN, CONST_N_PETROL_GRADE_ID) Then
            mCArrReportPetrol(i, CONST_PETROL_P_QUANTITY) = Format_PetrolQuantity(mCArrReportN(rowN, CONST_N_P_QUANTITY))
            mCArrReportPetrol(i, CONST_PETROL_R_QUANTITY) = Format_PetrolQuantity(mCArrReportN(rowN, CONST_N_R_QUANTITY))
            mCArrReportPetrol(i, CONST_PETROL_SUM_BALANCE) = Format_PetrolQuantity(mCArrReportN(rowN, CONST_N_SUM_BALANCE))
            mCArrReportPetrol(i, CONST_PETROL_SUM_PAY_QUANTITY) = Format_PetrolQuantity(mCArrReportN(rowN, CONST_N_SUM_PAY_QUANTITY))
            Exit For
         End If
      Next rowN
   Next i
   

BEFORE_EXIT:
   Exit Sub
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindQuantityOfEachPetrolGradeID")
   err.Raise gErrhandler.LastErrNo, "FindQuantityOfEachPetrolGradeID", gErrhandler.LastErrMsg
End Sub

Private Function Operate(blnPreview As Boolean, errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim strFormat As String
   Dim strprint As String
   Dim i As Long
   Dim j As Long
   Dim page As Integer
   Dim rowPetrol As Long
   Dim strTempMeter As String
   Dim penStyle As PenStyleSettings
   Dim LastY As Double
   Dim TextHeight As Double
   Dim FooterHeight As Double
   Dim lngCounterPetrolPage As Long
   Dim blnPrintEmptyRecordReachLimit As Boolean

   Operate = False
   
   If Not GetData(errcode) Then GoTo BEFORE_EXIT
   Call FindQuantityOfEachPetrolGradeID
   
   mStartPetrol = 1
   mMaxPetrol = MAX_PETROL
   mStartPosArrayM = 1
   lngCounterPetrolPage = 1
   blnPrintEmptyRecordReachLimit = False
   
With mVSP
   .PaperSize = pprA4
   .Orientation = orLandscape
   .MarginLeft = CONST_CUSTOM_MARGIN_LEFT 'G_MARGINLEFT
   .MarginRight = CONST_CUSTOM_MARGIN_RIGHT 'G_MARGINRIGHT
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP
   .StartDoc (True)
   
   penStyle = .penStyle
   
   .FontName = G_FONTNAMEDETAIL
   .fontSize = 12 'G_FONTSIZEDETAIL
   .fontBold = G_FONTBOLDDETAIL
   
   mblPrintLeftLine = True
   
   'Calculate Footer Height
   FooterHeight = 0
   FooterHeight = FooterHeight + 500
               
   strFormat = "<80|^20" & VSP_NEW_LINE
   strprint = "|หัวหน้าหน่วยบริการหล่อลื่น" & VSP_NEW_LINE
   Call CalculateTable(strFormat, strprint, FooterHeight)
   
   strprint = "ต้นฉบับ โรงงานศูนย์/สทลฯ สำเนา 1 ส่วนกลาง, สำเนา 2 พัสดุ ผู้เช่า ผู้ใช้, สำเนา 3 ผู้ทำรายงาน|วันที่......เดือน..........พ.ศ......" & VSP_NEW_LINE
   Call CalculateTable(strFormat, strprint, FooterHeight)
   'End Calculate Footer Height
   
   For i = 1 To mCArrReportM.ItemCount
      mTmpStartPosArrayM = i
      
      strTempMeter = ""
      
      'Start Build strPrint [1st]
                 '     1     2     3   [ 4     5     6     7     8     9    10    11    12    13    14    15    16    17    18    19    20]   21
      'strFormat = "^!7|>!7|^!3|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|^!7;"  '23 cols
      strFormat = "^!700|>!700|^!300|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|^!700" & VSP_NEW_LINE

      If Len(mCArrReportM(i, CONST_M_METER_D)) > 0 And Len(mCArrReportM(i, CONST_M_METER_T)) > 0 Then
         If mCArrReportM(i, CONST_M_METER_D) = mCArrReportM(i, CONST_M_METER_T) Then
            strTempMeter = mCArrReportM(i, CONST_M_METER_D)
         Else
            strTempMeter = "(" & mCArrReportM(i, CONST_M_METER_D) & ")" & " " & mCArrReportM(i, CONST_M_METER_T)
         End If
      Else
         If Len(mCArrReportM(i, CONST_M_METER_D)) > 0 Then
            strTempMeter = mCArrReportM(i, CONST_M_METER_D)
         ElseIf Len(mCArrReportM(i, CONST_M_METER_T)) > 0 Then
            strTempMeter = mCArrReportM(i, CONST_M_METER_T)
         End If
      End If
      
      strprint = mCArrReportM(i, CONST_M_DOH_NO) & "|" & strTempMeter & "|" & mCArrReportM(i, CONST_M_SERVICE_CODE) & "|"
      
      For rowPetrol = mStartPetrol To mMaxPetrol
         strprint = strprint & FindQuantityOfEachPetrolRequestID(i, rowPetrol) & "|"
      Next rowPetrol
      
      strprint = strprint & mCArrReportM(i, CONST_M_UPDATE_STOCK_DATETIME) & VSP_NEW_LINE
      'End Build strPrint [1st]
      
      'Calculate Table Before AddTable
      TextHeight = 0
      Call CalculateTable(strFormat, strprint, TextHeight) 'Calculate 1 record
      
      If i >= mCArrReportM.ItemCount - 2 Then  'Check if Last 2 records
                 '        1      2   [ 3     4     5     6     7     8     9    10    11    12    13    14    15    16    17    18    19]   21
         'strFormat = "^!7|^!10|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4| ^7;"  '22 cols
         strFormat = "^!700|^!1000|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|^!700" & VSP_NEW_LINE
         strprint = "|รวมน้ำมันที่ใช้|"
         For j = mStartPetrol To mMaxPetrol
            If Format_PetrolQuantity(mCArrReportPetrol(i, CONST_PETROL_SUM_PAY_QUANTITY)) = "" Then
               strprint = strprint & Format_PetrolQuantity(mCArrReportPetrol(i, CONST_PETROL_SUM_PAY_QUANTITY)) & "|"
            Else
               strprint = strprint & Format_Number(Format_PetrolQuantity(mCArrReportPetrol(i, CONST_PETROL_SUM_PAY_QUANTITY)), 1) & "|"
            End If
         Next j
         strprint = strprint & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, TextHeight) 'Calculate Summary record [1st]
         
         strprint = "|ยอดเหลือยกไป|"
         For j = mStartPetrol To mMaxPetrol
            If mCArrReportPetrol(i, CONST_PETROL_SUM_BALANCE) = "" Then
               strprint = strprint & mCArrReportPetrol(i, CONST_PETROL_SUM_BALANCE) & "|"
            Else
               strprint = strprint & Format_Number(mCArrReportPetrol(i, CONST_PETROL_SUM_BALANCE), 1) & "|"
            End If
         Next j
         strprint = strprint & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, TextHeight) 'Calculate Summary record  [2nd]
      End If
      
      'Start Build strPrint [2nd]
'      strFormat = "^!7|>!7|^!3|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|^!7;"  '23 cols
      strFormat = "^!700|>!700|^!300|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|^!700" & VSP_NEW_LINE
      strTempMeter = ""
      If Len(mCArrReportM(i, CONST_M_METER_D)) > 0 And Len(mCArrReportM(i, CONST_M_METER_T)) > 0 Then
         If mCArrReportM(i, CONST_M_METER_D) = mCArrReportM(i, CONST_M_METER_T) Then
            strTempMeter = Format_Number(mCArrReportM(i, CONST_M_METER_D), 0)
         Else
            strTempMeter = "(" & Format_Number(mCArrReportM(i, CONST_M_METER_D), 0) & ")" & " " & Format_Number(mCArrReportM(i, CONST_M_METER_T), 0)
         End If
      Else
         If Len(mCArrReportM(i, CONST_M_METER_D)) > 0 Then
            strTempMeter = Format_Number(mCArrReportM(i, CONST_M_METER_D), 0)
         ElseIf Len(mCArrReportM(i, CONST_M_METER_T)) > 0 Then
            strTempMeter = Format_Number(mCArrReportM(i, CONST_M_METER_T), 0)
         End If
      End If
      
      strprint = mCArrReportM(i, CONST_M_DOH_NO) & "|" & strTempMeter & "|" & mCArrReportM(i, CONST_M_SERVICE_CODE) & "|"
      
      For rowPetrol = mStartPetrol To mMaxPetrol
         'strPrint = strPrint & Format_Number(FindQuantityOfEachPetrolRequestID(i, rowPetrol), 1) & "|"
         If FindQuantityOfEachPetrolRequestID(i, rowPetrol) = "" Then
            strprint = strprint & FindQuantityOfEachPetrolRequestID(i, rowPetrol) & "|"
         Else
            strprint = strprint & Format_Number(FindQuantityOfEachPetrolRequestID(i, rowPetrol), 1) & "|"
         End If
      Next rowPetrol
      
      strprint = strprint & mCArrReportM(i, CONST_M_UPDATE_STOCK_DATETIME) & VSP_NEW_LINE
      'End Build strPrint [2nd]
      
      If .currentY + TextHeight + FooterHeight > .PageHeight - .MarginBottom Then 'Check if AddTable cause Over PageSize
         If mMaxPetrol < mCArrReportPetrol.ItemCount Then 'Check if Petrol has more than MAX_PETROL per page
            mStartPetrol = mMaxPetrol + 1
            lngCounterPetrolPage = lngCounterPetrolPage + 1
            mMaxPetrol = MAX_PETROL * lngCounterPetrolPage
            i = mStartPosArrayM - 1
            mFlagNextPageWithCompletePetrol = False
            .NewPage
            GoTo NEXT_STEP
         Else
            mStartPetrol = 1
            mMaxPetrol = MAX_PETROL
            mFlagNextPageWithCompletePetrol = True
            lngCounterPetrolPage = 1
            .NewPage
         End If
      ElseIf i = mCArrReportM.ItemCount Then
         If mMaxPetrol < mCArrReportPetrol.ItemCount Then 'Check if Petrol has more than MAX_PETROL per page
            'AddTable Last Record
            Call .AddTable(strFormat, "", strprint, mCol, , , , , , True)
            mLastYofPage = .currentY
            
            .penStyle = psDot
            Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
            .penStyle = penStyle
            
            'Print Empty Record till Reach Bottom of Page
            Do
               'Calculate AddTable
               TextHeight = 0
'               strFormat = "^!7|>!7|^!3|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|^!7;"  '23 cols
               strFormat = "^!700|>!700|^!300|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|^!700" & VSP_NEW_LINE '21 cols
               strprint = "||||||||||||||||||||||" & VSP_NEW_LINE
               Call CalculateTable(strFormat, strprint, TextHeight)
               
'               strFormat = "^!7|^!10|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4| ^7;"  '22 cols
               strFormat = "^!700|^!1000|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|^!700" & VSP_NEW_LINE '20 cols
               strprint = "|รวมน้ำมันที่ใช้|"
               For j = mStartPetrol To mMaxPetrol
                  strprint = strprint & Format_PetrolQuantity(mCArrReportPetrol(j, CONST_PETROL_SUM_PAY_QUANTITY)) & "|"
               Next j
               strprint = strprint & VSP_NEW_LINE
               Call CalculateTable(strFormat, strprint, TextHeight) 'Calculate Summary record [1st]
               
               strprint = "|ยอดเหลือยกไป|"
               For j = mStartPetrol To mMaxPetrol
                  strprint = strprint & mCArrReportPetrol(j, CONST_PETROL_SUM_BALANCE) & "|"
               Next j
               strprint = strprint & VSP_NEW_LINE
               Call CalculateTable(strFormat, strprint, TextHeight) 'Calculate Summary record  [2nd]
               
               If .currentY + TextHeight + FooterHeight > .PageHeight - .MarginBottom Then
                  blnPrintEmptyRecordReachLimit = True
               Else
                  blnPrintEmptyRecordReachLimit = False
'                  strFormat = "^!7|>!7|^!3|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|^!7;"  '23 cols
                  strFormat = "^!700|>!700|^!300|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|^!700" & VSP_NEW_LINE '20 cols
                  strprint = "||||||||||||||||||||||" & VSP_NEW_LINE
                  Call .AddTable(strFormat, "", strprint, mCol, , , , , , True)
               End If
            Loop While (Not blnPrintEmptyRecordReachLimit)
            
            Call .DrawLine(.MarginLeft, .currentY, .MarginLeft, mStartYofHeader) 'left line of data
            Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of data
            
            'strFormat = "^!7|^!10|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4| ^7;"  '22 cols
            strFormat = "^!700|^!1000|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|^!700" & VSP_NEW_LINE '20 cols
            strprint = "|รวมน้ำมันที่ใช้|"
            For j = mStartPetrol To mMaxPetrol
               strprint = strprint & Format_PetrolQuantity(mCArrReportPetrol(j, CONST_PETROL_SUM_PAY_QUANTITY)) & "|"
            Next j
            strprint = strprint & VSP_NEW_LINE
            Call .AddTable(strFormat, "", strprint, mCol, , , , , , True)
            Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 20)
            
            strprint = "|ยอดเหลือยกไป|"
            For j = mStartPetrol To mMaxPetrol
               strprint = strprint & mCArrReportPetrol(j, CONST_PETROL_SUM_BALANCE) & "|"
            Next j
            strprint = strprint & VSP_NEW_LINE
            Call .AddTable(strFormat, "", strprint, mCol, , , , , , True)
            Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 20)
            
            mStartPetrol = mMaxPetrol + 1
            lngCounterPetrolPage = lngCounterPetrolPage + 1
            mMaxPetrol = MAX_PETROL * lngCounterPetrolPage
            i = mStartPosArrayM - 1
            mFlagNextPageWithCompletePetrol = False
            
            .NewPage
            GoTo NEXT_STEP
         End If
      End If
      'End Calculate Table
      
      'AddTable Each Record
      Call .AddTable(strFormat, "", strprint, mCol, , , , , False, True)
      
      mLastYofPage = .currentY
      
      'Bottom Line of Each Record
      .penStyle = psDot
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
      .penStyle = penStyle
      
NEXT_STEP:
   Next i

PREV_STEP1:
   mblPrintLeftLine = False
   
   'Calculate AddTable
   TextHeight = 0
'   strFormat = "^!7|>!7|^!3|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|^!7;"  '23 cols
'   strPrint = "||||||||||||||||||||||;"
   
   strFormat = "^!700|>!700|^!300|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|^!700" & VSP_NEW_LINE '21 cols
   strprint = "||||||||||||||||||||" & VSP_NEW_LINE
   
   Call CalculateTable(strFormat, strprint, TextHeight)
   Call CalculateTable(strFormat, strprint, TextHeight)
   
'   strFormat = "^!7|^!10|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4| ^7;"  '22 cols
   strFormat = "^!700|^!1000|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|^!700" & VSP_NEW_LINE '20 cols
   
   strprint = "|รวมน้ำมันที่ใช้|"
   For j = mStartPetrol To mMaxPetrol
      If Format_PetrolQuantity(mCArrReportPetrol(j, CONST_PETROL_SUM_PAY_QUANTITY)) = "" Then
         strprint = strprint & Format_PetrolQuantity(mCArrReportPetrol(j, CONST_PETROL_SUM_PAY_QUANTITY)) & "|"
      Else
         strprint = strprint & Format_Number(Format_PetrolQuantity(mCArrReportPetrol(j, CONST_PETROL_SUM_PAY_QUANTITY)), 1) & "|"
      End If
   Next j
   strprint = strprint & VSP_NEW_LINE
   Call CalculateTable(strFormat, strprint, TextHeight) 'Calculate Summary record [1st]
   
   strprint = "|ยอดเหลือยกไป|"
   For j = mStartPetrol To mMaxPetrol
      If mCArrReportPetrol(j, CONST_PETROL_SUM_BALANCE) = "" Then
         strprint = strprint & mCArrReportPetrol(j, CONST_PETROL_SUM_BALANCE) & "|"
      Else
         strprint = strprint & Format_Number(mCArrReportPetrol(j, CONST_PETROL_SUM_BALANCE), 1) & "|"
      End If
   Next j
   strprint = strprint & VSP_NEW_LINE
   Call CalculateTable(strFormat, strprint, TextHeight) 'Calculate Summary record  [2nd]
   
   Do
      If .currentY + TextHeight + FooterHeight > .PageHeight - .MarginBottom Then
         blnPrintEmptyRecordReachLimit = True
      Else
         blnPrintEmptyRecordReachLimit = False
'         strFormat = "^!7|>!7|^!3|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|^!7;"  '23 cols
'         strPrint = "||||||||||||||||||||||;"

         strFormat = "^!700|>!700|^!300|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|^!700" & VSP_NEW_LINE '21 cols
         strprint = "||||||||||||||||||||" & VSP_NEW_LINE
         
         Call .AddTable(strFormat, "", strprint, mCol, , , , , , True)
      End If
   Loop While (Not blnPrintEmptyRecordReachLimit)
   
   Call .DrawLine(.MarginLeft, .currentY, .MarginLeft, mStartYofHeader) 'left line of data
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of data
   
'   strFormat = "^!7|^!10|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|^7;"  '22 cols
   strFormat = "^!700|^!1000|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|^!700" & VSP_NEW_LINE '20 cols
   strprint = "|รวมน้ำมันที่ใช้|"
   For i = mStartPetrol To mMaxPetrol
      If Format_PetrolQuantity(mCArrReportPetrol(i, CONST_PETROL_SUM_PAY_QUANTITY)) = "" Then
         strprint = strprint & Format_PetrolQuantity(mCArrReportPetrol(i, CONST_PETROL_SUM_PAY_QUANTITY)) & "|"
      Else
         strprint = strprint & Format_Number(Format_PetrolQuantity(mCArrReportPetrol(i, CONST_PETROL_SUM_PAY_QUANTITY)), 1) & "|"
      End If
   Next i
   strprint = strprint & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol, , , , , , True)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 20)
   
   strprint = "|ยอดเหลือยกไป|"
   For i = mStartPetrol To mMaxPetrol
      If strprint & mCArrReportPetrol(i, CONST_PETROL_SUM_BALANCE) = "" Then
         strprint = strprint & mCArrReportPetrol(i, CONST_PETROL_SUM_BALANCE) & "|"
      Else
         strprint = strprint & Format_Number(mCArrReportPetrol(i, CONST_PETROL_SUM_BALANCE), 1) & "|"
      End If
   Next i
   strprint = strprint & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol, , , , , , True)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 20)

   If mCArrReportM.ItemCount < 1 Then
      If .currentY + TextHeight + FooterHeight > .PageHeight - .MarginBottom Then 'Check if AddTable cause Over PageSize
         If mMaxPetrol < mCArrReportPetrol.ItemCount Then 'Check if Petrol has more than MAX_PETROL per page
            mStartPetrol = mMaxPetrol + 1
            lngCounterPetrolPage = lngCounterPetrolPage + 1
            mMaxPetrol = MAX_PETROL * lngCounterPetrolPage
            i = mStartPosArrayM - 1
            mFlagNextPageWithCompletePetrol = False
            .NewPage
            GoTo PREV_STEP1
         End If
      End If
   End If

   .EndDoc
      
   For page = 1 To .PageCount
      .StartOverlay page
      
      .currentY = mStartYofPageNo
      .currentX = (10.5 * 1440)
      .FontName = G_FONTNAMEPAGEDATE
      .fontSize = 12 'G_FONTSIZEPAGEDATE
      .fontBold = G_FONTBOLDPAGEDATE
      .Text = .PageCount
      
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


Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim i As Long

   If Not mblnPrintHeader Then GoTo BEFORE_EXIT
    
With mVSP
   .FontName = G_FONTNAMEHEADER
   .fontSize = 12 'G_FONTSIZEHEADER
   .fontBold = G_FONTBOLDHEADER
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of header
   
   If mFlagNextPageWithCompletePetrol Then
      mStartPosArrayM = mTmpStartPosArrayM  'First Record Pos of Each Page
   End If
   
   mStartYofHeader = .currentY
   
'   strFormat = "^!7|^!10|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!7;"  '22 cols
'   strPrint = "|การบริการ|   |||||||||||||||||||;"
   
   strFormat = "^!700|^!1000|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!700" & VSP_NEW_LINE '20 cols
   strprint = "|การบริการ| |||||||||||||||||" & VSP_NEW_LINE
   
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 2) 'line in header
   
   mStartYofHeader2 = .currentY
   
'   strFormat = "^!7|^!7|^!3|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|^!7;"  '23 cols
   strFormat = "^!700|^!700|>!300|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|^!700" & VSP_NEW_LINE '21 cols
   strprint = "หมายเลข  เครื่องจักร|มิเตอร์|รหัสบริการ |"
   
   For i = mStartPetrol To mMaxPetrol
      If Len(mCArrReportPetrol(i, CONST_PETROL_API_CODE)) <> 0 Or Len(mCArrReportPetrol(i, CONST_PETROL_SAE_CODE)) > 0 Then
         strprint = strprint & "  " & mCArrReportPetrol(i, CONST_PETROL_API_CODE) & vbCrLf & mCArrReportPetrol(i, CONST_PETROL_SAE_CODE) & "|"
      Else
         strprint = strprint & "  " & "|"
      End If
   Next i
   strprint = strprint & "น้ำมัน   หล่อลื่น" & VSP_NEW_LINE
   .StartTable
   Call .AddTable(strFormat, "", strprint, mCol, , , , , False)
   
   Call .TableCell(1, tcVertical, 1, 3)
   For i = 4 To MAX_PETROL + 3
      Call .TableCell(1, tcVertical, 1, i)
   Next i
   .EndTable
   
'   strFormat = "^!7|>!7|^!3|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|>!4|^!7;"  '23 cols

   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 4, 21) 'line in header
   
   strFormat = "^!700|>!700|^!300|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!447|^!700" & VSP_NEW_LINE '21 cols
   strprint = "|||"
   For i = mStartPetrol To mMaxPetrol
      strprint = strprint & mCArrReportPetrol(i, CONST_PETROL_UNIT_NAME) & "|"
   Next i
   strprint = strprint & "หน่วยนับ" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strFormat = "^!700|>!700|^!300|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|^!700" & VSP_NEW_LINE '21 cols
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 4, 21) 'line in header
   strprint = "|||"
   For i = mStartPetrol To mMaxPetrol
      If Format_PetrolQuantity(mCArrReportPetrol(i, CONST_PETROL_P_QUANTITY)) = "" Then
         strprint = strprint & Format_PetrolQuantity(mCArrReportPetrol(i, CONST_PETROL_P_QUANTITY)) & "|"
      Else
         strprint = strprint & Format_Number(Format_PetrolQuantity(mCArrReportPetrol(i, CONST_PETROL_P_QUANTITY)), 1) & "|"
      End If
   Next i
   strprint = strprint & "ยอดยกมา" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 4, 21) 'line in header
   
   strprint = "|||"
   For i = mStartPetrol To mMaxPetrol
      If Format_PetrolQuantity(mCArrReportPetrol(i, CONST_PETROL_R_QUANTITY)) = "" Then
         strprint = strprint & Format_PetrolQuantity(mCArrReportPetrol(i, CONST_PETROL_R_QUANTITY)) & "|"
      Else
         strprint = strprint & Format_Number(Format_PetrolQuantity(mCArrReportPetrol(i, CONST_PETROL_R_QUANTITY)), 1) & "|"
      End If
   Next i
   strprint = strprint & "เบิกใหม่/วันที่" & VSP_NEW_LINE
   .StartTable
   Call .AddTable(strFormat, "", strprint, mCol, , , , , False)
   Call .TableCell(11, tcFontSize, 1, 21)
   .EndTable
   
   strFormat = "^!700|>!700|^!300|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|>!447|^!700" & VSP_NEW_LINE '21 cols
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of header
   
   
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
Dim strprint As String

With mVSP
   If mblPrintLeftLine = True Then
      Call DrawLineVerticalSpecial(mVSP, mCol, "1|99" & VSP_NEW_LINE, 1, mStartYofHeader, mLastYofPage) 'left line  of header ,data
   End If
   
   strFormat = "<80|^20" & VSP_NEW_LINE
   .currentY = .currentY + 500
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 2)
   
   strprint = "|หัวหน้าหน่วยบริการหล่อลื่น" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "ต้นฉบับ โรงงานศูนย์/สทลฯ สำเนา 1 ส่วนกลาง, สำเนา 2 พัสดุ ผู้เช่า ผู้ใช้, สำเนา 3 ผู้ทำรายงาน|วันที่ " & mID(mSERVICE_BOSS_DATE, 1, 2) & "  เดือน " & ShortMonthTH(Val(mID(mSERVICE_BOSS_DATE, 4, 2))) & "  พ.ศ. " & mID(mSERVICE_BOSS_DATE, 7, 4) & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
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

   .FontName = G_FONTNAMEPAGEDATE
   .fontSize = 12 'G_FONTSIZEPAGEDATE
   .fontBold = G_FONTBOLDPAGEDATE
   
   strFormat = "<20|<50|<15|<15" & VSP_NEW_LINE
   
   If mSERVICE_TYPE = SEVICE_TYPE_CAR_FLAG Then
      strprint = "หน่วยบริการ" & space$(2) & mServiceTypeDesc & space$(2) & mDOH_NO_CAR & "|หน่วยงาน" & space$(2) & mORG_CODE_SCODE & space$(2) & mOrg_Name & "|เลขที่" & space$(2) & mParam("DOC_NO") & "|กรมทางหลวง" & VSP_NEW_LINE
   Else
      strprint = "หน่วยบริการ" & space$(2) & mServiceTypeDesc & "|หน่วยงาน" & space$(2) & mORG_CODE_SCODE & space$(2) & mOrg_Name & "|เลขที่" & space$(2) & mParam("DOC_NO") & "|กรมทางหลวง" & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol)

   .FontName = G_FONTNAMETOP
   .fontSize = G_FONTSIZETOP
   .fontBold = G_FONTBOLDTOP
   LastY = .currentY
   strFormat = "<25|^45|<15|<15" & VSP_NEW_LINE
   strprint = "|" & REPORT_NAME & " ||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   .FontName = G_FONTNAMEPAGEDATE
   .fontSize = 12 'G_FONTSIZEPAGEDATE
   .fontBold = G_FONTBOLDPAGEDATE
   .currentY = LastY
   strprint = "พนักงานหล่อลื่น" & "|||เริ่มใช้ 1 ก.พ. 2526" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   .FontName = G_FONTNAMETOP
   .fontSize = G_FONTSIZETOP
   .fontBold = G_FONTBOLDTOP
   LastY = .currentY
   strprint = "|ประจำเดือน" & space$(1) & mYEAR_MONTH & " ||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   .FontName = G_FONTNAMEPAGEDATE
   .fontSize = 12 'G_FONTSIZEPAGEDATE
   .fontBold = G_FONTBOLDPAGEDATE
   .currentY = LastY
   mStartYofPageNo = .currentY
   strprint = "1." & space$(2) & mSERVICE_NAME1 & "|||หน้าที่" & space$(2) & .CurrentPage & " ของ" & space$(7) & "หน้า" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "2." & space$(2) & mSERVICE_NAME2 & "|||สำเนาฉบับที่" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strFormat = "<40|<15|<15|<15|<15" & VSP_NEW_LINE
   strprint = "3." & space$(2) & mSERVICE_NAME3 & "||||วันที่" & space$(2) & mDOC_DATE & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)


   Call PrintHeader

   .FontName = G_FONTNAMEDETAIL
   .fontSize = 12 'G_FONTSIZEDETAIL
   .fontBold = G_FONTBOLDDETAIL
   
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

