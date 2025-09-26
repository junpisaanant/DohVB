VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSFA03"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport

Private Const MODULE_NAME As String = "clsRptEMSFA03"
Private Const REPORT_NAME As String = "แบบการแจ้งสงวนสิทธิ์การเรียกค่าปรับตามสัญญาจ้าง/ใบสั่งจ้าง"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date
Private mCArrReportN As CgrdArray

Private mCol() As Long
Private mP_SERVICE_TYPE_DESC As String
Private mBudgetEquipTypeDesc As String

'/* variable for service E10_GetF143*/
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
   
   Set mCArrReportN = New CgrdArray
   mCArrReportN.init (CONST_N_COL_COUNT)
   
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

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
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
   
   strServiceName = "E10_GetF143"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "F143_ID", mParam("F143_ID")) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   mF128ID = SASDGetValue(gSaSc, lngSout, "F128_ID")
   mF1281No = SASDGetValue(gSaSc, lngSout, "F1281_NO")
   mF1281Date = ThaiDate(SASDGetValue(gSaSc, lngSout, "F1281_DATE"))
   mF128No = SASDGetValue(gSaSc, lngSout, "F128_NO")
   mF128Date = ThaiLongDate(SASDGetValue(gSaSc, lngSout, "F128_DATE"))
   mF101No = SASDGetValue(gSaSc, lngSout, "F101_NO")
   mF101Date = ThaiDate(SASDGetValue(gSaSc, lngSout, "F101_DATE"))
   mExpireDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "EXPIRE_DATE"))
   mSupplierID = SASDGetValue(gSaSc, lngSout, "SUPPLIER_ID")
   mSupplierName = SASDGetValue(gSaSc, lngSout, "SUPPLIER_NAME")
   mSupplierType = SASDGetValue(gSaSc, lngSout, "SUPPLIER_TYPE")
   mFineRemark = SASDGetValue(gSaSc, lngSout, "FINE_REMARK")
   mF143ID = SASDGetValue(gSaSc, lngSout, "F143_ID")
   mOrgID = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   mBudgetType = SASDGetValue(gSaSc, lngSout, "BUDGET_TYPE")
   mF143No = SASDGetValue(gSaSc, lngSout, "F143_NO")
   mF143Date = ThaiDate(SASDGetValue(gSaSc, lngSout, "F143_DATE"))
   mAddr = SASDGetValue(gSaSc, lngSout, "ADDR")
   mSubject = SASDGetValue(gSaSc, lngSout, "SUBJECT")
   mInform = SASDGetValue(gSaSc, lngSout, "INFORM")
   mConsignDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "CONSIGN_DATE"))
   mFinePerDay = SASDGetValue(gSaSc, lngSout, "FINE_PERDAY")
   If mFinePerDay <> "" Then
      mFinePerDay = Format_Number(mFinePerDay)
   End If
   mFineStartDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "FINE_START_DATE"))
   mFineEndDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "FINE_END_DATE"))
   mFineDay = SASDGetValue(gSaSc, lngSout, "FINE_DAY")
   mAuthSection = SASDGetValue(gSaSc, lngSout, "AUTH_SECTION")
   mAuthTel = SASDGetValue(gSaSc, lngSout, "AUTH_TEL")
   mAuthName = SASDGetValue(gSaSc, lngSout, "AUTH_NAME")
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(blnPreview As Boolean, Errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim strprint As String
   Dim strformat As String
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
      
      .StartDoc (True)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 14 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      strformat = "<8|<92;"
      strprint = "เรื่อง|" & mSubject & ";"
      Call .AddTable(strformat, "", strprint, mCol)
      strprint = "เรียน|" & mInform & ";"
      Call .AddTable(strformat, "", strprint, mCol)
      
      strformat = "<8|<23|^34|^10|^25;"
      strprint = "อ้างถึง|สัญญาจ้าง/ใบสั่งจ้าง เลขที่|" & mF128No & "|ลงวันที่|" & mF128Date & ";"
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotLine(mVSP, strformat, 3, 3)
      Call DrawDotLine(mVSP, strformat, 5, 5)
      
      
      ' SupplierType = ท่าน/ห้าง
      If mSupplierType = "S" Then
         strformat = "^12<|35|^53;"
         Call CalText(mVSP, strformat, mSupplierName, 3, retData)
         If UBound(retData) >= 0 Then
            strprint = "|ตามสัญญาจ้าง/ใบสั่งจ้างที่อ้างถึง ท่าน/ห้าง|" & retData(0) & ";"
         Else
            strprint = "|ตามสัญญาจ้าง/ใบสั่งจ้างที่อ้างถึง ท่าน/ห้าง|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 3, 3)
         
         strformat = "<64|<7|^9|>20;"
         If UBound(retData) = 1 Then
            strprint = "" & retData(1) & "|/บริษัท||ซึ่งเป็นผู้รับจ้างตกลงจะ;"
         ElseIf UBound(retData) = 2 Then
            strprint = "" & retData(1) & retData(2) & "|/บริษัท||ซึ่งเป็นผู้รับจ้างตกลงจะ;"
         Else
            strprint = "|/บริษัท||ซึ่งเป็นผู้รับจ้างตกลงจะ;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 1, 1)
         Call DrawDotLine(mVSP, strformat, 3, 3)
         
         strformat = "<52|^7|^6|^11|^5|^7|>12;"
         strprint = "ส่งมอบงาน  ตามสัญญาจ้าง/ใบสั่งจ้างให้แล้วเสร็จบริบูรณ์  ภายในวันที่|" & Left$(mExpireDate, 2) & "|เดือน|" & LongMonthTH(Mid$(mExpireDate, 4, 2)) & "|พ.ศ.|" & Right$(mExpireDate, 4) & "|แต่ท่าน/ห้าง;"
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 2, 2)
         Call DrawDotLine(mVSP, strformat, 4, 4)
         Call DrawDotLine(mVSP, strformat, 6, 6)
         
         strformat = "^100|^0;"
         Call CalText(mVSP, strformat, mSupplierName, 1, retData)
         If UBound(retData) >= 0 Then
            strprint = "" & retData(0) & "|;"
         Else
            strprint = "|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 1, 1)
         
         strformat = "^24|^7|^9|^33|^6|^6|^15;"
         If UBound(retData) > 0 Then
            strprint = "" & retData(1) & "|/บริษัท||ได้ส่งมอบงานแล้วเสร็จบริบูรณ์  เมื่อวันที่|" & Left$(mConsignDate, 2) & "|เดือน|" & LongMonthTH(Mid$(mConsignDate, 4, 2)) & ";"
         Else
            strprint = "|/บริษัท||ได้ส่งมอบงานแล้วเสร็จบริบูรณ์  เมื่อวันที่|" & Left$(mConsignDate, 2) & "|เดือน|" & LongMonthTH(Mid$(mConsignDate, 4, 2)) & ";"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 1, 1)
         Call DrawDotLine(mVSP, strformat, 3, 3)
         Call DrawDotLine(mVSP, strformat, 5, 5)
         Call DrawDotLine(mVSP, strformat, 7, 7)
         
         strformat = "^6|^9|>85;"
         strprint = "พ.ศ.|" & Right$(mConsignDate, 4) & "|ซึ่งได้ล่วงเลยกำหนดเวลาส่งมอบไปแล้วอันเป็นการผิดสัญญา  และกรมทางหลวงได้มีหนังสือแจ้งการปรับให้ท่าน/ห้าง;"
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 2, 2)
         
         strformat = "^100|^0;"
         Call CalText(mVSP, strformat, mSupplierName, 1, retData)
         If UBound(retData) >= 0 Then
            strprint = "" & retData(0) & "|;"
         Else
            strprint = "|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 1, 1)
         
         strformat = "^24|^7|^9|<60;"
         If UBound(retData) > 0 Then
            strprint = "" & retData(1) & "|/บริษัท||ทราบแล้ว นั้น;"
         Else
            strprint = "|/บริษัท||ทราบแล้ว นั้น;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 1, 1)
         Call DrawDotLine(mVSP, strformat, 3, 3)
         
         strformat = "^12|<53|^35;"
         Call CalText(mVSP, strformat, mSupplierName, 3, retData)
         If UBound(retData) >= 0 Then
            strprint = "|ฉะนั้น  กรมทางหลวง  จึงขอสงวนสิทธิ์ในการเรียกค่าปรับจากท่าน/ห้าง|" & retData(0) & ";"
         Else
            strprint = "|ฉะนั้น  กรมทางหลวง  จึงขอสงวนสิทธิ์ในการเรียกค่าปรับจากท่าน/ห้าง|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 3, 3)
         
         strformat = "<86|^7|^7;"
         If UBound(retData) = 1 Then
            strprint = "" & retData(1) & "|/บริษัท|;"
         ElseIf UBound(retData) = 2 Then
            strprint = "" & retData(1) & retData(2) & "|/บริษัท|;"
         ElseIf UBound(retData) = 3 Then
            strprint = "" & retData(1) & retData(2) & retData(3) & "|/บริษัท|;"
         Else
            strprint = "|/บริษัท|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 1, 1)
         Call DrawDotLine(mVSP, strformat, 3, 3)
           
      ' SupplierType = บริษัท
      ElseIf mSupplierType = "C" Then
         strformat = "^12<|35|^6|^7|^40;"
         Call CalText(mVSP, strformat, mSupplierName, 5, retData)
         If UBound(retData) >= 0 Then
            strprint = "|ตามสัญญาจ้าง/ใบสั่งจ้างที่อ้างถึง ท่าน/ห้าง||/บริษัท|" & retData(0) & ";"
         Else
            strprint = "|ตามสัญญาจ้าง/ใบสั่งจ้างที่อ้างถึง ท่าน/ห้าง||/บริษัท|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 3, 3)
         Call DrawDotLine(mVSP, strformat, 5, 5)
         
         strformat = "<80|>20;"
         If UBound(retData) = 1 Then
            strprint = "" & retData(1) & "|ซึ่งเป็นผู้รับจ้างตกลงจะ;"
         ElseIf UBound(retData) = 2 Then
            strprint = "" & retData(1) & retData(2) & "|ซึ่งเป็นผู้รับจ้างตกลงจะ;"
         Else
            strprint = "|ซึ่งเป็นผู้รับจ้างตกลงจะ;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 1, 1)
         
         strformat = "<52|^7|^6|^11|^5|^7|>12;"
         strprint = "ส่งมอบงาน  ตามสัญญาจ้าง/ใบสั่งจ้างให้แล้วเสร็จบริบูรณ์  ภายในวันที่|" & Left$(mExpireDate, 2) & "|เดือน|" & LongMonthTH(Mid$(mExpireDate, 4, 2)) & "|พ.ศ.|" & Right$(mExpireDate, 4) & "|แต่ท่าน/ห้าง;"
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 2, 2)
         Call DrawDotLine(mVSP, strformat, 4, 4)
         Call DrawDotLine(mVSP, strformat, 6, 6)
         
         strformat = "^9|^7|^84;"
         Call CalText(mVSP, strformat, mSupplierName, 3, retData)
         If UBound(retData) >= 0 Then
            strprint = "|/บริษัท|" & retData(0) & ";"
         Else
            strprint = "|/บริษัท|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 1, 1)
         Call DrawDotLine(mVSP, strformat, 3, 3)
         
         strformat = "^40|^33|^6|^6|^15;"
         If UBound(retData) > 0 Then
            strprint = "" & retData(1) & "|ได้ส่งมอบงานแล้วเสร็จบริบูรณ์  เมื่อวันที่|" & Left$(mConsignDate, 2) & "|เดือน|" & LongMonthTH(Mid$(mConsignDate, 4, 2)) & ";"
         Else
            strprint = "|ได้ส่งมอบงานแล้วเสร็จบริบูรณ์  เมื่อวันที่|" & Left$(mConsignDate, 2) & "|เดือน|" & LongMonthTH(Mid$(mConsignDate, 4, 2)) & ";"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 1, 1)
         Call DrawDotLine(mVSP, strformat, 3, 3)
         Call DrawDotLine(mVSP, strformat, 5, 5)
         
         strformat = "^6|^9|>85;"
         strprint = "พ.ศ.|" & Right$(mConsignDate, 4) & "|ซึ่งได้ล่วงเลยกำหนดเวลาส่งมอบไปแล้วอันเป็นการผิดสัญญา  และกรมทางหลวงได้มีหนังสือแจ้งการปรับให้ท่าน/ห้าง;"
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 2, 2)
         
         strformat = "^9|^7|^84;"
         Call CalText(mVSP, strformat, mSupplierName, 3, retData)
         If UBound(retData) >= 0 Then
            strprint = "|/บริษัท|" & retData(0) & "|;"
         Else
            strprint = "|/บริษัท||;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 1, 1)
         Call DrawDotLine(mVSP, strformat, 3, 3)
         
         strformat = "^40|<60;"
         If UBound(retData) > 0 Then
            strprint = "" & retData(1) & "|ทราบแล้ว นั้น;"
         Else
            strprint = "|ทราบแล้ว นั้น;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 1, 1)
         
         strformat = "^12|<53|^8|^7|^20;"
         Call CalText(mVSP, strformat, mSupplierName, 5, retData)
         If UBound(retData) >= 0 Then
            strprint = "|ฉะนั้น  กรมทางหลวง  จึงขอสงวนสิทธิ์ในการเรียกค่าปรับจากท่าน/ห้าง||/บริษัท|" & retData(0) & ";"
         Else
            strprint = "|ฉะนั้น  กรมทางหลวง  จึงขอสงวนสิทธิ์ในการเรียกค่าปรับจากท่าน/ห้าง||/บริษัท|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 3, 3)
         Call DrawDotLine(mVSP, strformat, 5, 5)

         strformat = "<100|^0;"
         If UBound(retData) = 1 Then
            strprint = "" & retData(1) & "|;"
         ElseIf UBound(retData) = 2 Then
            strprint = "" & retData(1) & retData(2) & "|;"
         ElseIf UBound(retData) = 3 Then
            strprint = "" & retData(1) & retData(2) & retData(3) & "|;"
         ElseIf UBound(retData) = 4 Then
            strprint = "" & retData(1) & retData(2) & retData(3) & retData(4) & "|;"
         ElseIf UBound(retData) = 5 Then
            strprint = "" & retData(1) & retData(2) & retData(3) & retData(4) & retData(5) & "|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 1, 1)
      End If
      
      strformat = "<12|^21|^13|^7|^6|^15|^5|^8;"
      strprint = "เป็นรายวันๆ ละ|" & mFinePerDay & "|บาท ตั้งแต่วันที่|" & Left$(mFineStartDate, 2) & "|เดือน|" & LongMonthTH(Mid$(mFineStartDate, 4, 2)) & "|พ.ศ.|" & Right$(mFineStartDate, 4) & ";"
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotLine(mVSP, strformat, 2, 2)
      Call DrawDotLine(mVSP, strformat, 4, 4)
      Call DrawDotLine(mVSP, strformat, 6, 6)
      Call DrawDotLine(mVSP, strformat, 8, 8)

      strformat = "<10|^6|^6|^15|^5|^7|^5|^7|^12|^22|^5;"
''      strprint = "จนถึงวันที่|" & Left$(mFineEndDate, 2) & "|เดือน|" & LongMonthTH(Mid$(mFineEndDate, 4, 2)) & "|พ.ศ.|" & Right$(mFineEndDate, 4) & "|รวม|" & mFineDay & "|วัน  เป็นเงิน|" & Format_Number(CDbl(mFinePerDay) * CDbl(mFineDay)) & "|บาท;"
      strprint = "จนถึงวันที่|" & Left$(mFineEndDate, 2) & "|เดือน|" & LongMonthTH(Mid$(mFineEndDate, 4, 2)) & "|พ.ศ.|" & Right$(mFineEndDate, 4) & "|รวม|" & mFineDay & "|วัน  เป็นเงิน|"
      If mFinePerDay <> "" And mFineDay <> "" Then
         strprint = strprint & Format_Number(CDbl(mFinePerDay) * CDbl(mFineDay)) & "|บาท;"
      Else
         strprint = strprint & "|บาท;"
      End If
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotLine(mVSP, strformat, 2, 2)
      Call DrawDotLine(mVSP, strformat, 4, 4)
      Call DrawDotLine(mVSP, strformat, 6, 6)
      Call DrawDotLine(mVSP, strformat, 8, 8)
      Call DrawDotLine(mVSP, strformat, 10, 10)

      strformat = "^12|<88;"
      strprint = "|จึงเรียนมาเพื่อทราบ;"
      Call .AddTable(strformat, "", strprint, mCol)
      
      strformat = "^50|<50;"
      strprint = "|ขอแสดงความนับถือ;"
      Call .AddTable(strformat, "", strprint, mCol)
      
      strformat = "<50|^50;"
      Call CalText(mVSP, strformat, mAuthSection, 1, retData)
      If UBound(retData) >= 0 Then
         strprint = "" & retData(0) & "|;"
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 1, 1)
      Else
         strprint = "|;"
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 1, 1)
      End If

      strformat = "<5|^45|^50;"
      Call CalText(mVSP, strformat, mAuthTel, 2, retData)
      If UBound(retData) >= 0 Then
         strprint = "โทร|" & retData(0) & "|;"
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 2, 2)
      Else
         strprint = "โทร||;"
         Call .AddTable(strformat, "", strprint, mCol)
         Call DrawDotLine(mVSP, strformat, 2, 2)
      End If
      
      strformat = "^12|<88;"
      strprint = "|ได้รับต้นฉบับหนังสือแจ้งสงวนสิทธิ์การเรียกค่าปรับแล้ว;"
      Call .AddTable(strformat, "", strprint, mCol)
      
      strformat = ">41|^30|<29;"
      strprint = "ลงชื่อ||ผู้รับจ้าง/ตัวแทนผู้รับจ้าง;"
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotLine(mVSP, strformat, 2, 2)
      
      strformat = ">41|^30|<29;"
      strprint = "(|" & "" & "|);"
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotLine(mVSP, strformat, 2, 2)
      
      strformat = "^35|^6|^30|<29;"
      strprint = "|ลงชื่อ||ตัวแทนผู้ว่าจ้าง;"
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotLine(mVSP, strformat, 3, 3)
      
      mLastY = .currentY
      strformat = ">41|^30|<29;"
      strprint = "(|" & "" & "|);"
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotLine(mVSP, strformat, 2, 2)
      .currentY = mLastY
      
      strformat = "^12|^88;"
      strprint = "|" & mAuthName & ";"
      Call .AddTable(strformat, "", strprint, mCol)
      
      strformat = "^35|^6|^7|^6|^15|^5|^8|^19;"
      strprint = "|วันที่||เดือน||พ.ศ.||;"
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotLine(mVSP, strformat, 3, 3)
      Call DrawDotLine(mVSP, strformat, 5, 5)
      Call DrawDotLine(mVSP, strformat, 7, 7)
      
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

   Dim strprint As String
   Dim strformat As String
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
      
      strformat = "^85|<15;"
      strprint = "|พ. 1-43;"
      Call .AddTable(strformat, "", strprint, mCol)
      
      strprint = "|กรมทางหลวง;"
      Call .AddTable(strformat, "", strprint, mCol)
      
      strformat = "^85|<5|<10;"
      
      strprint = "|เริ่มใช้|  มี.ค. 33;"
      Call .AddTable(strformat, "", strprint, mCol)

      .penStyle = psDot
      .currentY = .currentY - 100
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
      .penStyle = psSolid
      
      .currentY = .currentY + 960 ' ( 5 mm From KRUT Tail)
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP
      
      strformat = "^10|^80|^10;"
      strprint = "|แบบการแจ้งสงวนสิทธิ์การเรียกค่าปรับตามสัญญาจ้าง/ใบสั่งจ้าง|;"
      Call .AddTable(strformat, "", strprint, mCol)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 14 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      .FreeLine
      mLastY = .currentY
      strformat = "<40|^20|<40;"
      strprint = "ที่  " & mF143No & "||;"
      Call .AddTable(strformat, "", strprint, mCol)
      
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      
      .currentY = mLastY
      
      strprint = "||" & gUser.Org_Name & "  " & gUser.Org_SHORT_ADDR & ";"
      Call .AddTable(strformat, "", strprint, mCol)
      
      .currentY = mLastY
      .FreeLine
      .currentY = .currentY - 100
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
      .FreeLine
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
      .FreeLine
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
      .penStyle = psSolid
      .currentY = .currentY + 100
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 14 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      .FreeLine
      
      '4  9  5  19 3  10

      'strformat = "^55|^5|^6|^6|^15|^6|^7;"
      strformat = "^50|^5|^8|^6|^18|^5|^8;"
      
      strprint = "|วันที่|" & Left$(mF143Date, 2) & "|เดือน|" & LongMonthTH(Mid$(mF143Date, 4, 2)) & "|พ.ศ.|" & Right$(mF143Date, 4) & ";"
      Call .AddTable(strformat, "", strprint, mCol)
      .penStyle = psDot
      .currentY = .currentY - 100
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 5, 5)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 7, 7)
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

   Dim strprint As String
   Dim strformat As String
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

Private Sub CalculateTable(ByVal strformat As String, ByVal strprint As String, ByRef TextHeight As Double)
On Error GoTo ErrHandle
   
   With mVSP
      .CalcTable = VSP_CalTable(strformat, .PageWidth - .MarginLeft - .MarginRight, mCol) & strprint

      TextHeight = TextHeight + .TextHei
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTable")
   Err.Raise gErrhandler.LastErrNo, "CalculateTable", gErrhandler.LastErrMsg
End Sub

 
