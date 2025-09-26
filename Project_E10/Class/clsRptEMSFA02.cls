VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSFA02"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport

Private Const MODULE_NAME As String = "clsRptEMSFA02"
Private Const REPORT_NAME As String = "แบบแจ้งการปรับตามสัญญาซื้อขาย/ใบสั่งซื้อ"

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

'/* variable for service E10_GetF140*/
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
Private mF140ID As String
Private mOrgID As String
Private mBudgetType As String
Private mF140No As String
Private mF140Date As String
Private mAddr As String
Private mSubject As String
Private mInform As String
Private mContractNo As String
Private mFinePerDay As String
Private mPayAt As String
Private mAuthSection As String
Private mAuthTel As String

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
   
   strServiceName = "E10_GetF140"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "F140_ID", mParam("F140_ID")) Then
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
   mF140ID = SASDGetValue(gSaSc, lngSout, "F140_ID")
   mOrgID = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   mBudgetType = SASDGetValue(gSaSc, lngSout, "BUDGET_TYPE")
   mF140No = SASDGetValue(gSaSc, lngSout, "F140_NO")
   mF140Date = ThaiDate(SASDGetValue(gSaSc, lngSout, "F140_DATE"))
   mAddr = SASDGetValue(gSaSc, lngSout, "ADDR")
   mSubject = SASDGetValue(gSaSc, lngSout, "SUBJECT")
   mInform = SASDGetValue(gSaSc, lngSout, "INFORM")
   mContractNo = SASDGetValue(gSaSc, lngSout, "CONTRACT_NO")
   mFinePerDay = SASDGetValue(gSaSc, lngSout, "FINE_PERDAY")
   If mFinePerDay <> "" Then
      mFinePerDay = Format_Number(mFinePerDay)
   End If
   mPayAt = SASDGetValue(gSaSc, lngSout, "PAY_AT")
   mAuthSection = SASDGetValue(gSaSc, lngSout, "AUTH_SECTION")
   mAuthTel = SASDGetValue(gSaSc, lngSout, "AUTH_TEL")
   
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
   Dim TextHeight As Double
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
      strprint = "อ้างถึง|สัญญาซื้อขาย/ใบสั่งซื้อ เลขที่|" & mF128No & "|ลงวันที่|" & mF128Date & ";"
      Call .AddTable(strformat, "", strprint, mCol)
      mLastY = .currentY
      .currentY = .currentY - 100
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 5, 5)
      .penStyle = psSolid
      .currentY = mLastY
           
      If mSupplierType = "S" Then
         strformat = "^12<|35|^53;"
         Call CalText(mVSP, strformat, mSupplierName, 3, retData)
         If UBound(retData) >= 0 Then
            strprint = "|ตามสัญญาซื้อขาย/ใบสั่งซื้อที่อ้างถึง ท่าน/ห้าง|" & retData(0) & ";"
         Else
            strprint = "|ตามสัญญาซื้อขาย/ใบสั่งซื้อที่อ้างถึง ท่าน/ห้าง|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
         .penStyle = psSolid
         .currentY = mLastY
         
         strformat = "<64|<7|^9|>20;"
         If UBound(retData) = 1 Then
            strprint = "" & retData(1) & "|/บริษัท||ซึ่งเป็นผู้ขายตกลงจะ;"
         ElseIf UBound(retData) = 2 Then
            strprint = "" & retData(1) & retData(2) & "|/บริษัท||ซึ่งเป็นผู้ขายตกลงจะ;"
         Else
            strprint = "|/บริษัท||ซึ่งเป็นผู้ขายตกลงจะ;"
         End If
         
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
         .penStyle = psSolid
         .currentY = mLastY
         
         strformat = "<40|^7|^6|^11|^5|^7|<24;"
         strprint = "ส่งมอบสิ่งของที่ซื้อขายให้ครบถ้วนถูกต้อง ภายในวันที่|" & Left$(mExpireDate, 2) & "|เดือน|" & LongMonthTH(Mid$(mExpireDate, 4, 2)) & "|พ.ศ.|" & Right$(mExpireDate, 4) & "|นั้น;"
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 2, 2)
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 4, 4)
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 6, 6)
         .penStyle = psSolid
         .currentY = mLastY
         
         strformat = "<12|<52|^36;"
         Call CalText(mVSP, strformat, mSupplierName, 3, retData)
         If UBound(retData) >= 0 Then
            strprint = "|บัดนี้ ได้ล่วงเลยกำหนดเวลาส่งมอบสิ่งของตามสัญญาแล้ว แต่ท่าน/ห้าง|" & retData(0) & ";"
         Else
            strprint = "|บัดนี้ ได้ล่วงเลยกำหนดเวลาส่งมอบสิ่งของตามสัญญาแล้ว แต่ท่าน/ห้าง|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
         .penStyle = psSolid
         .currentY = mLastY
         
         strformat = "<85|^7|^8;"
         If UBound(retData) = 1 Then
            strprint = "" & retData(1) & "|/บริษัท||;"
         ElseIf UBound(retData) = 2 Then
            strprint = "" & retData(1) & retData(2) & "|/บริษัท|;"
         ElseIf UBound(retData) = 3 Then
            strprint = "" & retData(1) & retData(2) & retData(3) & "|/บริษัท|;"
         Else
            strprint = "|/บริษัท||ยังไม่ส่งมอบสิ่งของ;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
         .penStyle = psSolid
         .currentY = mLastY
         
         strprint = "ยังไม่ส่งมอบสิ่งของให้ครบถ้วนถูกต้องตามสัญญา|||;"
         Call .AddTable(strformat, "", strprint, mCol)
         
         strformat = "<12|<38|^50;"
         Call CalText(mVSP, strformat, mSupplierName, 3, retData)
         If UBound(retData) >= 0 Then
            strprint = "|ฉะนั้น กรมทางหลวงจึงเรียกค่าปรับจาก ท่าน/ห้าง|" & retData(0) & ";"
         Else
            strprint = "|ฉะนั้น กรมทางหลวงจึงเรียกค่าปรับจาก ท่าน/ห้าง|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
         .penStyle = psSolid
         .currentY = mLastY
         
         strformat = "<66|<7|<7|>20;"
         If UBound(retData) = 1 Then
            strprint = "" & retData(1) & "|/บริษัท||ตามข้อกำหนดในสัญญา;"
         ElseIf UBound(retData) = 2 Then
            strprint = "" & retData(1) & retData(2) & "|/บริษัท||ตามข้อกำหนดในสัญญา;"
         Else
            strprint = "|/บริษัท||ตามข้อกำหนดในสัญญา;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
         .penStyle = psSolid
         .currentY = mLastY
         
         strformat = "<4|^23|^16|^57;"
         Call CalText(mVSP, strformat, mSupplierName, 4, retData)
         If UBound(retData) >= 0 Then
            strprint = "ข้อ|" & mContractNo & "|โดยให้ ท่าน/ห้าง|" & retData(0) & ";"
         Else
            strprint = "ข้อ|" & mContractNo & "|โดยให้ ท่าน/ห้าง|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 2, 2)
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 4, 4)
         .penStyle = psSolid
         .currentY = mLastY
         
         strformat = "<69|^7|^8|^16;"
         If UBound(retData) = 1 Then
            strprint = "" & retData(1) & "|/บริษัท||นำเงินค่าปรับวันละ;"
         ElseIf UBound(retData) = 2 Then
            strprint = "" & retData(1) & retData(2) & "|/บริษัท||นำเงินค่าปรับวันละ;"
         Else
            strprint = "|/บริษัท||นำเงินค่าปรับวันละ;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
         .penStyle = psSolid
         .currentY = mLastY
      'End SupplierType = "S"
         
      ElseIf mSupplierType = "C" Then
         strformat = "^12<|35|^6|^7|^40;"
         Call CalText(mVSP, strformat, mSupplierName, 5, retData)
         If UBound(retData) >= 0 Then
            strprint = "|ตามสัญญาซื้อขาย/ใบสั่งซื้อที่อ้างถึง ท่าน/ห้าง||/บริษัท|" & retData(0) & ";"
         Else
            strprint = "|ตามสัญญาซื้อขาย/ใบสั่งซื้อที่อ้างถึง ท่าน/ห้าง|||/บริษัท|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 5, 5)
         .penStyle = psSolid
         .currentY = mLastY
         
         strformat = "<80|>20;"
         If UBound(retData) = 1 Then
            strprint = "" & retData(1) & "|ซึ่งเป็นผู้ขายตกลงจะ;"
         ElseIf UBound(retData) = 2 Then
            strprint = "" & retData(1) & retData(2) & "|ซึ่งเป็นผู้ขายตกลงจะ;"
         Else
            strprint = "|ซึ่งเป็นผู้ขายตกลงจะ;"
         End If
         
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
         .penStyle = psSolid
         .currentY = mLastY

         strformat = "<40|^7|^6|^11|^5|^7|<24;"
         strprint = "ส่งมอบสิ่งของที่ซื้อขายให้ครบถ้วนถูกต้อง ภายในวันที่|" & Left$(mExpireDate, 2) & "|เดือน|" & LongMonthTH(Mid$(mExpireDate, 4, 2)) & "|พ.ศ.|" & Right$(mExpireDate, 4) & "|นั้น;"
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 2, 2)
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 4, 4)
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 6, 6)
         .penStyle = psSolid
         .currentY = mLastY

         strformat = "<12|<52|^4|^7|^25;"
         Call CalText(mVSP, strformat, mSupplierName, 5, retData)
         If UBound(retData) >= 0 Then
            strprint = "|บัดนี้ ได้ล่วงเลยกำหนดเวลาส่งมอบสิ่งของตามสัญญาแล้ว แต่ท่าน/ห้าง||/บริษัท|" & retData(0) & ";"
         Else
            strprint = "|บัดนี้ ได้ล่วงเลยกำหนดเวลาส่งมอบสิ่งของตามสัญญาแล้ว แต่ท่าน/ห้าง||/บริษัท|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 5, 5)
         .penStyle = psSolid
         .currentY = mLastY

         strformat = "<100|^0;"
         If UBound(retData) = 1 Then
            strprint = "" & retData(1) & "|;"
         ElseIf UBound(retData) = 2 Then
            strprint = "" & retData(1) & retData(2) & "|;"
         ElseIf UBound(retData) = 3 Then
            strprint = "" & retData(1) & retData(2) & retData(3) & "|;"
         ElseIf UBound(retData) = 4 Then
            strprint = "" & retData(1) & retData(2) & retData(3) & retData(4) & "|;"
         Else
            strprint = "|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
         .penStyle = psSolid
         .currentY = mLastY

         strprint = "ยังไม่ส่งมอบสิ่งของให้ครบถ้วนถูกต้องตามสัญญา|||;"
         Call .AddTable(strformat, "", strprint, mCol)

         strformat = "<12|<38|^3|^7|^40;"
         Call CalText(mVSP, strformat, mSupplierName, 5, retData)
         If UBound(retData) >= 0 Then
            strprint = "|ฉะนั้น กรมทางหลวงจึงเรียกค่าปรับจาก ท่าน/ห้าง||/บริษัท|" & retData(0) & ";"
         Else
            strprint = "|ฉะนั้น กรมทางหลวงจึงเรียกค่าปรับจาก ท่าน/ห้าง||/บริษัท|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 5, 5)
         .penStyle = psSolid
         .currentY = mLastY

         strformat = "<80|>20;"
         If UBound(retData) = 1 Then
            strprint = "" & retData(1) & "|ตามข้อกำหนดในสัญญา;"
         ElseIf UBound(retData) = 2 Then
            strprint = "" & retData(1) & retData(2) & "|ตามข้อกำหนดในสัญญา;"
         Else
            strprint = "|ตามข้อกำหนดในสัญญา;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
         .penStyle = psSolid
         .currentY = mLastY

         strformat = "<4|^23|^16|^10|^7|^40;"
         Call CalText(mVSP, strformat, mSupplierName, 6, retData)
         If UBound(retData) >= 0 Then
            strprint = "ข้อ|" & mContractNo & "|โดยให้ ท่าน/ห้าง||/บริษัท|" & retData(0) & ";"
         Else
            strprint = "ข้อ|" & mContractNo & "|โดยให้ ท่าน/ห้าง||/บริษัท|;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 2, 2)
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 4, 4)
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 6, 6)
         .penStyle = psSolid
         .currentY = mLastY

         strformat = "<84|^16;"
         If UBound(retData) = 1 Then
            strprint = "" & retData(1) & "|นำเงินค่าปรับวันละ;"
         ElseIf UBound(retData) = 2 Then
            strprint = "" & retData(1) & retData(2) & "|นำเงินค่าปรับวันละ;"
         Else
            strprint = "|นำเงินค่าปรับวันละ;"
         End If
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
         .penStyle = psSolid
         .currentY = mLastY
         
      'End SupplierType = "C"
      
      End If
      
      
      strformat = "^20|^5|>75;"
      strprint = "" & mFinePerDay & "|บาท|นับตั้งแต่วันถัดจากวันครบกำหนดตามสัญญาซื้อขาย/ใบสั่งซื้อ  จนถึงวันที่ท่านได้นำสิ่งของมามอบให้;"
      Call .AddTable(strformat, "", strprint, mCol)
      mLastY = .currentY
      .currentY = .currentY - 100
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
      .penStyle = psSolid
      .currentY = mLastY

      strformat = "<83|>17;"
      strprint = "จนครบถ้วนถูกต้องตามสัญญาแล้ว  หรือวันบอกเลิกสัญญาไปชำระ ณ  กองการบัญชีและการเงินกรมทางหลวงหรือ|(สน.ทล., แขวงฯ,;"
      Call .AddTable(strformat, "", strprint, mCol)
      mLastY = .currentY
      .currentY = .currentY - 100
      .penStyle = psDot
      .penStyle = psSolid
      .currentY = mLastY

      strformat = "<16|^84;"
      Call CalText(mVSP, strformat, mPayAt, 2, retData)
      If UBound(retData) >= 0 Then
         strprint = "ศูนย์ฯ, โครงการฯ)|" & retData(0) & ";"
      Else
         strprint = "ศูนย์ฯ, โครงการฯ)|;"
      End If
      Call .AddTable(strformat, "", strprint, mCol)
      mLastY = .currentY
      .currentY = .currentY - 100
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 2, 2)
      .penStyle = psSolid
      .currentY = mLastY

      If UBound(retData) > 0 Then
         strformat = "<50|^50;"
         If UBound(retData) = 1 Then
            strprint = "" & retData(1) & "|;"
         End If

         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
         .penStyle = psSolid
         .currentY = mLastY
      End If


      strformat = "^12|<88;"
      strprint = "|จึงเรียนมาเพื่อทราบ;"
      Call .AddTable(strformat, "", strprint, mCol)

      strformat = "^50|<50;"
      strprint = "|ขอแสดงความนับถือ;"
      Call .AddTable(strformat, "", strprint, mCol)

      .FreeLine
      strformat = "<40|^60;"
      Call CalText(mVSP, strformat, mAuthSection, 1, retData)
      If UBound(retData) = 0 Then
         strprint = "" & retData(0) & "|;"
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
         .penStyle = psSolid
         .currentY = mLastY
      ElseIf UBound(retData) > 0 Then
         strformat = "65|35;"
         Call CalText(mVSP, strformat, mAuthSection, 1, retData)
         If UBound(retData) = 0 Then
            strprint = "" & retData(0) & "|;"
            Call .AddTable(strformat, "", strprint, mCol)
            mLastY = .currentY
            .currentY = .currentY - 100
            .penStyle = psDot
            Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
            .penStyle = psSolid
            .currentY = mLastY
         Else
            strprint = "" & retData(0) & "|;"
            Call .AddTable(strformat, "", strprint, mCol)
            mLastY = .currentY
            .currentY = .currentY - 100
            .penStyle = psDot
            Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
            .penStyle = psSolid
            .currentY = mLastY
            strprint = "" & retData(1) & "|;"
            Call .AddTable(strformat, "", strprint, mCol)
            mLastY = .currentY
            .currentY = .currentY - 100
            .penStyle = psDot
            Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
            .penStyle = psSolid
            .currentY = mLastY
         End If
      Else
         strprint = "|;"
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
         .penStyle = psSolid
         .currentY = mLastY
      End If

      strformat = "<5|^35|^60;"
      Call CalText(mVSP, strformat, mAuthTel, 2, retData)
      If UBound(retData) = 0 Then
         strprint = "โทร|" & retData(0) & "|;"
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 2, 2)
         .penStyle = psSolid
         .currentY = mLastY
      ElseIf UBound(retData) > 0 Then
         strformat = "<5|^60|^35;"
         Call CalText(mVSP, strformat, mAuthTel, 2, retData)
         If UBound(retData) = 0 Then
            strprint = "โทร|" & retData(0) & "|;"
            Call .AddTable(strformat, "", strprint, mCol)
            mLastY = .currentY
            .currentY = .currentY - 100
            .penStyle = psDot
            Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 2, 2)
            .penStyle = psSolid
            .currentY = mLastY
         Else
            strprint = "โทร|" & retData(0) & "|;"
            Call .AddTable(strformat, "", strprint, mCol)
            mLastY = .currentY
            .currentY = .currentY - 100
            .penStyle = psDot
            Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 2, 2)
            .penStyle = psSolid
            .currentY = mLastY
            strformat = "<65|^35;"
            If UBound(retData) = 1 Then
               strprint = "" & retData(1) & "|;"
            Else
               strprint = "" & retData(1) & retData(2) & "|;"
            End If
            Call .AddTable(strformat, "", strprint, mCol)
            mLastY = .currentY
            .currentY = .currentY - 100
            .penStyle = psDot
            Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 1)
            .penStyle = psSolid
            .currentY = mLastY
         End If
      Else
         strprint = "โทร||;"
         Call .AddTable(strformat, "", strprint, mCol)
         mLastY = .currentY
         .currentY = .currentY - 100
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 2, 2)
         .penStyle = psSolid
         .currentY = mLastY
      End If

      .FreeLine
      mLastY = .currentY
      strformat = "<10|<90;"
      .FontBold = True
      strprint = "หมายเหตุ|;"
      Call .AddTable(strformat, "", strprint, mCol)
      .currentY = mLastY
      .FontBold = False
      strprint = "|ถ้ามีการรับมอบสิ่งของต้องบอกสงวนสิทธิ์อีกครั้งตามมาตรา 381 วรรคท้ายด้วย;"
      Call .AddTable(strformat, "", strprint, mCol)
      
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

   If Not mblnPrintHeader Then GoTo BEFORE_EXIT
   
   With mVSP
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      
      'Print KRUT (fixed position)
      Call mVSP.DrawPicture(LoadResPicture("KRUT", vbResBitmap), 5175, G_MARGINTOP, 1600, 1900)
      
      .currentY = G_MARGINTOP + 172.8  '( 3 mm From KRUT Wing )
      
      strformat = "^85|<15;"
      strprint = "|พ. 1-40;"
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
      strprint = "|แบบแจ้งการปรับตามสัญญาซื้อขาย/ใบสั่งซื้อ|;"
      Call .AddTable(strformat, "", strprint, mCol)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 14 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      .FreeLine
      mLastY = .currentY
      strformat = "<40|^20|<40;"
      strprint = "ที่  " & mF140No & "||;"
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
      
      strformat = "^50|^5|^8|^6|^18|^5|^8;"
      
      strprint = "|วันที่|" & Left$(mF140Date, 2) & "|เดือน|" & LongMonthTH(Mid$(mF140Date, 4, 2)) & "|พ.ศ.|" & Right$(mF140Date, 4) & ";"
      Call .AddTable(strformat, "", strprint, mCol)

      .currentY = .currentY - 100
      .penStyle = psDot
      .FontSize = 25
      
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 3, 3)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 5, 5)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 7, 7)
      
      .FontSize = G_FONTSIZEDETAIL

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
 
