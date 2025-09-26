VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF703"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport

Private Const MODULE_NAME As String = "clsRptEMSF703"
Private Const REPORT_NAME As String = "แบบการแจ้งสงวนสิทธิ์การเรียกค่าปรับตามสัญญาจ้าง/ใบสั่งจ้าง"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date
Private mCArrReportN As CGrdArray

Private mCol() As Long
Private mP_SERVICE_TYPE_DESC As String
Private mBudgetEquipTypeDesc As String

'/* variable for service E7_GetF143*/
Private mF128ID As String
Private mF1281No As String
Private mF1281Date As String
Private mF128No As String
Private mF128Date As String
Private mF101No As String
Private mF101Date As String
Private mExpireDate As String
Private mSupplierID As String
Private mSupplierName As String
Private mSupplierType As String
Private mFineRemark As String
Private mF143ID As String
Private mOrgID As String
Private mBudgetType As String
Private mF143No As String
Private mF143Date As String
Private mAddr As String
Private mSubject As String
Private mInform As String
Private mConsignDate As String
Private mFinePerDay As String
Private mFineStartDate As String
Private mFineEndDate As String
Private mFineDay As String
Private mAuthSection As String
Private mAuthTel As String
Private mAuthName As String


Private Const CONST_N_COL_COUNT = 8

Private Const CONST_N_PART_CODE = 0
Private Const CONST_N_PART_NAME = 1
Private Const CONST_N_PREV_QUANTITY = 2
Private Const CONST_N_PREV_DATE = 3
Private Const CONST_N_PETROL_QUANTITY = 4
Private Const CONST_N_UNIT_SHORT_NAME = 5
Private Const CONST_N_PRICE = 6
Private Const CONST_N_REQ_DESC = 7


Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   mdteNow = Now
   
   Set mCArrReportN = New CGrdArray
   mCArrReportN.Init (CONST_N_COL_COUNT)
   
   mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Set mCArrReportN = Nothing
   Exit Sub
   
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub


Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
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
    Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(Errcode As Long) As Boolean
End Function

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


Private Function Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   Previews = Operate(True, Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(False, Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg

End Function

Private Function GetData(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   GetData = False
   
   strServiceName = "E7_GetF143"
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "F143_ID", mParam("F143_ID")) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   mF128ID = SASDGetValue(gSASc, lngSout, "F128_ID")
   mF1281No = SASDGetValue(gSASc, lngSout, "F1281_NO")
   mF1281Date = ThaiDate(SASDGetValue(gSASc, lngSout, "F1281_DATE"))
   mF128No = SASDGetValue(gSASc, lngSout, "F128_NO")
   mF128Date = ThaiLongDate(SASDGetValue(gSASc, lngSout, "F128_DATE"))
   mF101No = SASDGetValue(gSASc, lngSout, "F101_NO")
   mF101Date = ThaiDate(SASDGetValue(gSASc, lngSout, "F101_DATE"))
   mExpireDate = ThaiDate(SASDGetValue(gSASc, lngSout, "EXPIRE_DATE"))
   mSupplierID = SASDGetValue(gSASc, lngSout, "SUPPLIER_ID")
   mSupplierName = SASDGetValue(gSASc, lngSout, "SUPPLIER_NAME")
   mSupplierType = SASDGetValue(gSASc, lngSout, "SUPPLIER_TYPE")
   mFineRemark = SASDGetValue(gSASc, lngSout, "FINE_REMARK")
   mF143ID = SASDGetValue(gSASc, lngSout, "F143_ID")
   mOrgID = SASDGetValue(gSASc, lngSout, "ORG_ID")
   mBudgetType = SASDGetValue(gSASc, lngSout, "BUDGET_TYPE")
   mF143No = SASDGetValue(gSASc, lngSout, "F143_NO")
   mF143Date = ThaiDate(SASDGetValue(gSASc, lngSout, "F143_DATE"))
   mAddr = SASDGetValue(gSASc, lngSout, "ADDR")
   mSubject = SASDGetValue(gSASc, lngSout, "SUBJECT")
   mInform = SASDGetValue(gSASc, lngSout, "INFORM")
   mConsignDate = ThaiDate(SASDGetValue(gSASc, lngSout, "CONSIGN_DATE"))
   mFinePerDay = Format_Number(SASDGetValue(gSASc, lngSout, "FINE_PERDAY"))
   mFineStartDate = ThaiDate(SASDGetValue(gSASc, lngSout, "FINE_START_DATE"))
   mFineEndDate = ThaiDate(SASDGetValue(gSASc, lngSout, "FINE_END_DATE"))
   mFineDay = SASDGetValue(gSASc, lngSout, "FINE_DAY")
   mAuthSection = SASDGetValue(gSASc, lngSout, "AUTH_SECTION")
   mAuthTel = SASDGetValue(gSASc, lngSout, "AUTH_TEL")
   mAuthName = SASDGetValue(gSASc, lngSout, "AUTH_NAME")
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(blnPreview As Boolean, Errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim strPrint As String
   Dim strFormat As String
   Dim i As Long
   Dim mLastY As Double
   Dim retData() As String

   Operate = False
   
   If Not GetData(Errcode) Then GoTo BEFORE_EXIT
   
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
      .FontSize = 14 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      strFormat = "<8|<92" & VSP_NEW_LINE
      strPrint = "เรื่อง|" & mSubject & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      strPrint = "เรียน|" & mInform & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = "<8|<23|^34|^10|^25" & VSP_NEW_LINE
      strPrint = "อ้างถึง|สัญญาจ้าง/ใบสั่งจ้าง เลขที่|" & mF128No & "|ลงวันที่|" & mF128Date & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotLine(mVSP, strFormat, 3, 3)
      Call DrawDotLine(mVSP, strFormat, 5, 5)
      
      
      ' SupplierType = ท่าน/ห้าง
      If mSupplierType = "S" Then
         strFormat = "^12<|35|^53" & VSP_NEW_LINE
         Call CalText(mVSP, strFormat, mSupplierName, 3, retData)
         If UBound(retData) >= 0 Then
            strPrint = "|ตามสัญญาจ้าง/ใบสั่งจ้างที่อ้างถึง ท่าน/ห้าง|" & retData(0) & VSP_NEW_LINE
         Else
            strPrint = "|ตามสัญญาจ้าง/ใบสั่งจ้างที่อ้างถึง ท่าน/ห้าง|" & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 3, 3)
         
         strFormat = "<64|<7|^9|>20" & VSP_NEW_LINE
         If UBound(retData) = 1 Then
            strPrint = "" & retData(1) & "|/บริษัท||ซึ่งเป็นผู้รับจ้างตกลงจะ" & VSP_NEW_LINE
         ElseIf UBound(retData) = 2 Then
            strPrint = "" & retData(1) & retData(2) & "|/บริษัท||ซึ่งเป็นผู้รับจ้างตกลงจะ" & VSP_NEW_LINE
         Else
            strPrint = "|/บริษัท||ซึ่งเป็นผู้รับจ้างตกลงจะ" & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 1, 1)
         Call DrawDotLine(mVSP, strFormat, 3, 3)
         
         strFormat = "<52|^7|^6|^11|^5|^7|>12" & VSP_NEW_LINE
         strPrint = "ส่งมอบงาน  ตามสัญญาจ้าง/ใบสั่งจ้างให้แล้วเสร็จบริบูรณ์  ภายในวันที่|" & Left$(mExpireDate, 2) & "|เดือน|" & LongMonthTH(mID$(mExpireDate, 4, 2)) & "|พ.ศ.|" & Right$(mExpireDate, 4) & "|แต่ท่าน/ห้าง" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 2, 2)
         Call DrawDotLine(mVSP, strFormat, 4, 4)
         Call DrawDotLine(mVSP, strFormat, 6, 6)
         
         strFormat = "^100|^0" & VSP_NEW_LINE
         Call CalText(mVSP, strFormat, mSupplierName, 1, retData)
         If UBound(retData) >= 0 Then
            strPrint = "" & retData(0) & "|" & VSP_NEW_LINE
         Else
            strPrint = "|" & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 1, 1)
         
         strFormat = "^24|^7|^9|^33|^6|^6|^15" & VSP_NEW_LINE
         If UBound(retData) > 0 Then
            strPrint = "" & retData(1) & "|/บริษัท||ได้ส่งมอบงานแล้วเสร็จบริบูรณ์  เมื่อวันที่|" & Left$(mConsignDate, 2) & "|เดือน|" & LongMonthTH(mID$(mConsignDate, 4, 2)) & VSP_NEW_LINE
         Else
            strPrint = "|/บริษัท||ได้ส่งมอบงานแล้วเสร็จบริบูรณ์  เมื่อวันที่|" & Left$(mConsignDate, 2) & "|เดือน|" & LongMonthTH(mID$(mConsignDate, 4, 2)) & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 1, 1)
         Call DrawDotLine(mVSP, strFormat, 3, 3)
         Call DrawDotLine(mVSP, strFormat, 5, 5)
         Call DrawDotLine(mVSP, strFormat, 7, 7)
         
         strFormat = "^6|^9|>85" & VSP_NEW_LINE
         strPrint = "พ.ศ.|" & Right$(mConsignDate, 4) & "|ซึ่งได้ล่วงเลยกำหนดเวลาส่งมอบไปแล้วอันเป็นการผิดสัญญา  และกรมทางหลวงได้มีหนังสือแจ้งการปรับให้ท่าน/ห้าง" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 2, 2)
         
         strFormat = "^100|^0" & VSP_NEW_LINE
         Call CalText(mVSP, strFormat, mSupplierName, 1, retData)
         If UBound(retData) >= 0 Then
            strPrint = "" & retData(0) & "|" & VSP_NEW_LINE
         Else
            strPrint = "|" & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 1, 1)
         
         strFormat = "^24|^7|^9|<60" & VSP_NEW_LINE
         If UBound(retData) > 0 Then
            strPrint = "" & retData(1) & "|/บริษัท||ทราบแล้ว นั้น" & VSP_NEW_LINE
         Else
            strPrint = "|/บริษัท||ทราบแล้ว นั้น" & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 1, 1)
         Call DrawDotLine(mVSP, strFormat, 3, 3)
         
         strFormat = "^12|<53|^35" & VSP_NEW_LINE
         Call CalText(mVSP, strFormat, mSupplierName, 3, retData)
         If UBound(retData) >= 0 Then
            strPrint = "|ฉะนั้น  กรมทางหลวง  จึงขอสงวนสิทธิ์ในการเรียกค่าปรับจากท่าน/ห้าง|" & retData(0) & VSP_NEW_LINE
         Else
            strPrint = "|ฉะนั้น  กรมทางหลวง  จึงขอสงวนสิทธิ์ในการเรียกค่าปรับจากท่าน/ห้าง|" & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 3, 3)
         
         strFormat = "<86|^7|^7" & VSP_NEW_LINE
         If UBound(retData) = 1 Then
            strPrint = "" & retData(1) & "|/บริษัท|" & VSP_NEW_LINE
         ElseIf UBound(retData) = 2 Then
            strPrint = "" & retData(1) & retData(2) & "|/บริษัท|" & VSP_NEW_LINE
         ElseIf UBound(retData) = 3 Then
            strPrint = "" & retData(1) & retData(2) & retData(3) & "|/บริษัท|" & VSP_NEW_LINE
         Else
            strPrint = "|/บริษัท|" & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 1, 1)
         Call DrawDotLine(mVSP, strFormat, 3, 3)
           
      ' SupplierType = บริษัท
      ElseIf mSupplierType = "C" Then
         strFormat = "^12<|35|^6|^7|^40" & VSP_NEW_LINE
         Call CalText(mVSP, strFormat, mSupplierName, 5, retData)
         If UBound(retData) >= 0 Then
            strPrint = "|ตามสัญญาจ้าง/ใบสั่งจ้างที่อ้างถึง ท่าน/ห้าง||/บริษัท|" & retData(0) & VSP_NEW_LINE
         Else
            strPrint = "|ตามสัญญาจ้าง/ใบสั่งจ้างที่อ้างถึง ท่าน/ห้าง||/บริษัท|" & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 3, 3)
         Call DrawDotLine(mVSP, strFormat, 5, 5)
         
         strFormat = "<80|>20" & VSP_NEW_LINE
         If UBound(retData) = 1 Then
            strPrint = "" & retData(1) & "|ซึ่งเป็นผู้รับจ้างตกลงจะ" & VSP_NEW_LINE
         ElseIf UBound(retData) = 2 Then
            strPrint = "" & retData(1) & retData(2) & "|ซึ่งเป็นผู้รับจ้างตกลงจะ" & VSP_NEW_LINE
         Else
            strPrint = "|ซึ่งเป็นผู้รับจ้างตกลงจะ" & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 1, 1)
         
         strFormat = "<52|^7|^6|^11|^5|^7|>12" & VSP_NEW_LINE
         strPrint = "ส่งมอบงาน  ตามสัญญาจ้าง/ใบสั่งจ้างให้แล้วเสร็จบริบูรณ์  ภายในวันที่|" & Left$(mExpireDate, 2) & "|เดือน|" & LongMonthTH(mID$(mExpireDate, 4, 2)) & "|พ.ศ.|" & Right$(mExpireDate, 4) & "|แต่ท่าน/ห้าง" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 2, 2)
         Call DrawDotLine(mVSP, strFormat, 4, 4)
         Call DrawDotLine(mVSP, strFormat, 6, 6)
         
         strFormat = "^9|^7|^84" & VSP_NEW_LINE
         Call CalText(mVSP, strFormat, mSupplierName, 3, retData)
         If UBound(retData) >= 0 Then
            strPrint = "|/บริษัท|" & retData(0) & VSP_NEW_LINE
         Else
            strPrint = "|/บริษัท|" & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 1, 1)
         Call DrawDotLine(mVSP, strFormat, 3, 3)
         
         strFormat = "^40|^33|^6|^6|^15" & VSP_NEW_LINE
         If UBound(retData) > 0 Then
            strPrint = "" & retData(1) & "|ได้ส่งมอบงานแล้วเสร็จบริบูรณ์  เมื่อวันที่|" & Left$(mConsignDate, 2) & "|เดือน|" & LongMonthTH(mID$(mConsignDate, 4, 2)) & VSP_NEW_LINE
         Else
            strPrint = "|ได้ส่งมอบงานแล้วเสร็จบริบูรณ์  เมื่อวันที่|" & Left$(mConsignDate, 2) & "|เดือน|" & LongMonthTH(mID$(mConsignDate, 4, 2)) & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 1, 1)
         Call DrawDotLine(mVSP, strFormat, 3, 3)
         Call DrawDotLine(mVSP, strFormat, 5, 5)
         
         strFormat = "^6|^9|>85" & VSP_NEW_LINE
         strPrint = "พ.ศ.|" & Right$(mConsignDate, 4) & "|ซึ่งได้ล่วงเลยกำหนดเวลาส่งมอบไปแล้วอันเป็นการผิดสัญญา  และกรมทางหลวงได้มีหนังสือแจ้งการปรับให้ท่าน/ห้าง" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 2, 2)
         
         strFormat = "^9|^7|^84" & VSP_NEW_LINE
         Call CalText(mVSP, strFormat, mSupplierName, 3, retData)
         If UBound(retData) >= 0 Then
            strPrint = "|/บริษัท|" & retData(0) & "|" & VSP_NEW_LINE
         Else
            strPrint = "|/บริษัท||" & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 1, 1)
         Call DrawDotLine(mVSP, strFormat, 3, 3)
         
         strFormat = "^40|<60" & VSP_NEW_LINE
         If UBound(retData) > 0 Then
            strPrint = "" & retData(1) & "|ทราบแล้ว นั้น" & VSP_NEW_LINE
         Else
            strPrint = "|ทราบแล้ว นั้น" & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 1, 1)
         
         strFormat = "^12|<53|^8|^7|^20" & VSP_NEW_LINE
         Call CalText(mVSP, strFormat, mSupplierName, 5, retData)
         If UBound(retData) >= 0 Then
            strPrint = "|ฉะนั้น  กรมทางหลวง  จึงขอสงวนสิทธิ์ในการเรียกค่าปรับจากท่าน/ห้าง||/บริษัท|" & retData(0) & VSP_NEW_LINE
         Else
            strPrint = "|ฉะนั้น  กรมทางหลวง  จึงขอสงวนสิทธิ์ในการเรียกค่าปรับจากท่าน/ห้าง||/บริษัท|" & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 3, 3)
         Call DrawDotLine(mVSP, strFormat, 5, 5)

         strFormat = "<100|^0" & VSP_NEW_LINE
         If UBound(retData) = 1 Then
            strPrint = "" & retData(1) & "|" & VSP_NEW_LINE
         ElseIf UBound(retData) = 2 Then
            strPrint = "" & retData(1) & retData(2) & "|" & VSP_NEW_LINE
         ElseIf UBound(retData) = 3 Then
            strPrint = "" & retData(1) & retData(2) & retData(3) & "|" & VSP_NEW_LINE
         ElseIf UBound(retData) = 4 Then
            strPrint = "" & retData(1) & retData(2) & retData(3) & retData(4) & "|" & VSP_NEW_LINE
         ElseIf UBound(retData) = 5 Then
            strPrint = "" & retData(1) & retData(2) & retData(3) & retData(4) & retData(5) & "|" & VSP_NEW_LINE
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 1, 1)
      End If
      
      strFormat = "<12|^21|^13|^7|^6|^15|^5|^8" & VSP_NEW_LINE
      strPrint = "เป็นรายวันๆ ละ|" & mFinePerDay & "|บาท ตั้งแต่วันที่|" & Left$(mFineStartDate, 2) & "|เดือน|" & LongMonthTH(mID$(mFineStartDate, 4, 2)) & "|พ.ศ.|" & Right$(mFineStartDate, 4) & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotLine(mVSP, strFormat, 2, 2)
      Call DrawDotLine(mVSP, strFormat, 4, 4)
      Call DrawDotLine(mVSP, strFormat, 6, 6)
      Call DrawDotLine(mVSP, strFormat, 8, 8)

      strFormat = "<10|^6|^6|^15|^5|^7|^5|^7|^12|^22|^5" & VSP_NEW_LINE
      strPrint = "จนถึงวันที่|" & Left$(mFineEndDate, 2) & "|เดือน|" & LongMonthTH(mID$(mFineEndDate, 4, 2)) & "|พ.ศ.|" & Right$(mFineEndDate, 4) & "|รวม|" & mFineDay & "|วัน  เป็นเงิน|" & Format_Number(CDbl(mFinePerDay) * CDbl(mFineDay)) & "|บาท" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotLine(mVSP, strFormat, 2, 2)
      Call DrawDotLine(mVSP, strFormat, 4, 4)
      Call DrawDotLine(mVSP, strFormat, 6, 6)
      Call DrawDotLine(mVSP, strFormat, 8, 8)
      Call DrawDotLine(mVSP, strFormat, 10, 10)

      strFormat = "^12|<88" & VSP_NEW_LINE
      strPrint = "|จึงเรียนมาเพื่อทราบ" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = "^50|<50" & VSP_NEW_LINE
      strPrint = "|ขอแสดงความนับถือ" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = "<50|^50" & VSP_NEW_LINE
      Call CalText(mVSP, strFormat, mAuthSection, 1, retData)
      If UBound(retData) >= 0 Then
         strPrint = "" & retData(0) & "|" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 1, 1)
      Else
         strPrint = "|" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 1, 1)
      End If

      strFormat = "<5|^45|^50" & VSP_NEW_LINE
      Call CalText(mVSP, strFormat, mAuthTel, 2, retData)
      If UBound(retData) >= 0 Then
         strPrint = "โทร|" & retData(0) & "|" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 2, 2)
      Else
         strPrint = "โทร||" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawDotLine(mVSP, strFormat, 2, 2)
      End If
      
      strFormat = "^12|<88" & VSP_NEW_LINE
      strPrint = "|ได้รับต้นฉบับหนังสือแจ้งสงวนสิทธิ์การเรียกค่าปรับแล้ว" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = ">41|^30|<29" & VSP_NEW_LINE
      strPrint = "ลงชื่อ||ผู้รับจ้าง/ตัวแทนผู้รับจ้าง" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotLine(mVSP, strFormat, 2, 2)
      
      strFormat = ">41|^30|<29" & VSP_NEW_LINE
      strPrint = "(|" & "" & "|)" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotLine(mVSP, strFormat, 2, 2)
      
      strFormat = "^35|^6|^30|<29" & VSP_NEW_LINE
      strPrint = "|ลงชื่อ||ตัวแทนผู้ว่าจ้าง" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotLine(mVSP, strFormat, 3, 3)
      
      mLastY = .currentY
      strFormat = ">41|^30|<29" & VSP_NEW_LINE
      strPrint = "(|" & "" & "|)" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotLine(mVSP, strFormat, 2, 2)
      .currentY = mLastY
      
      strFormat = "^12|^88" & VSP_NEW_LINE
      strPrint = "|" & mAuthName & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = "^35|^6|^7|^6|^15|^5|^8|^19" & VSP_NEW_LINE
      strPrint = "|วันที่||เดือน||พ.ศ.||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotLine(mVSP, strFormat, 3, 3)
      Call DrawDotLine(mVSP, strFormat, 5, 5)
      Call DrawDotLine(mVSP, strFormat, 7, 7)
      
      .EndDoc
   End With
   
   
   Operate = True


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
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
    Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeader()
On Error GoTo ErrHandle

   Dim strPrint As String
   Dim strFormat As String
   Dim mLastY As Double
   Dim mStartYTableHeader As Double

   If Not mblnPrintHeader Then GoTo BEFORE_EXIT
   
   With mVSP
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      
      'Print KRUT (fixed position)
      
      Call mVSP.DrawPicture(LoadResPicture("KRUT", vbResBitmap), 5175, G_MARGINTOP, 1600, 1900)
      
      .currentY = G_MARGINTOP + 172.8  '( 3 mm From KRUT Wing )
      
      strFormat = "^85|<15" & VSP_NEW_LINE
      strPrint = "|พ. 1-43" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strPrint = "|กรมทางหลวง" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = "^85|<5|<10" & VSP_NEW_LINE
      
      strPrint = "|เริ่มใช้|  มี.ค. 33" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)

      .penStyle = psDot
      .currentY = .currentY - 100
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)
      .penStyle = psSolid
      
      .currentY = .currentY + 960 ' ( 5 mm From KRUT Tail)
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP
      
      strFormat = "^10|^80|^10" & VSP_NEW_LINE
      strPrint = "|แบบการแจ้งสงวนสิทธิ์การเรียกค่าปรับตามสัญญาจ้าง/ใบสั่งจ้าง|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 14 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      .FreeLine
      mLastY = .currentY
      strFormat = "<40|^20|<40" & VSP_NEW_LINE
      strPrint = "ที่  " & mF143No & "||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      
      .currentY = mLastY
      
      strPrint = "||" & gUser.Org_Name & "  " & gUser.Org_SHORT_ADDR & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .currentY = mLastY
      .FreeLine
      .currentY = .currentY - 100
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)
      .FreeLine
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)
      .FreeLine
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)
      .penStyle = psSolid
      .currentY = .currentY + 100
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 14 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      .FreeLine
      
      '4  9  5  19 3  10

      'strformat = "^55|^5|^6|^6|^15|^6|^7;"
      strFormat = "^50|^5|^8|^6|^18|^5|^8" & VSP_NEW_LINE
      
      strPrint = "|วันที่|" & Left$(mF143Date, 2) & "|เดือน|" & LongMonthTH(mID$(mF143Date, 4, 2)) & "|พ.ศ.|" & Right$(mF143Date, 4) & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, mCol)
      .penStyle = psDot
      .currentY = .currentY - 100
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 5, 5)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 7, 7)
      .penStyle = psSolid
      .currentY = .currentY + 100
      
      .FreeLine
      
   End With
   
   
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   Dim strPrint As String
   Dim strFormat As String
   Dim mLastY As Double

   If Not mblnNewPage Then GoTo BEFORE_EXIT
      
   With mVSP
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      
      Call PrintHeader
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub

Private Sub CalculateTable(ByVal strFormat As String, ByVal strPrint As String, ByRef TextHeight As Double)
On Error GoTo ErrHandle
   
   With mVSP
      .CalcTable = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & strPrint

      TextHeight = TextHeight + .TextHei
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTable")
   Err.Raise gErrhandler.LastErrNo, "CalculateTable", gErrhandler.LastErrMsg
End Sub

 
