VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR806"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR806"
Private Const SCREEN_ID As String = "EMSR806"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private mOverleyY As Double
Private Const CONST_FORMAT_HEADER_REPORT = "<60|^20|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE

Private Const CONST_FORMAT_HEADER_TABLE_EQ_TYPE_1 = "^2|^3|^3|^4|^3|^3|^3|^2|^2|^2|^5|^3|^6|^3" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE_EQ_TYPE_2 = "^2|^3|^3|^4|^3|^3|^3|^2|^2|^2|^2|^3|^3|^3|^3|^3" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE_EQ_TYPE = "^2|^3|^3|<4|>3|>3|>3|^2|^2|^2|^2|>3|^3|>3|>3|^3" & VSP_NEW_LINE

Private Const CONST_FORMAT_HEADER_TABLE_ORG_1 = "^2|^4|^4|^3|^3|^3|^2|^2|^2|^5|^2|^6|^3" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE_ORG_2 = "^2|^4|^4|^3|^3|^3|^2|^2|^2|^2|^3|^2|^3|^3|^3" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE_ORG = "^2|^4|<4|>3|>3|>3|^2|^2|^2|^2|>3|^2|>3|>3|^3" & VSP_NEW_LINE

Private Const CONST_FORMAT_TOTAL_TABLE_EQ_TYPE = "^2|^3|^3|<4|>3|>3|>3|^2|^2|^2|^2|>3|^3|>3|>3|^3" & VSP_NEW_LINE
Private Const CONST_FORMAT_TOTAL_TABLE_ORG = "^2|^4|<4|>3|>3|>3|^2|^2|^2|^2|>3|^2|>3|>3|^3" & VSP_NEW_LINE

Private Const BOXCHECKYES = "þ"
Private Const BOXCHECKNO = "o"


Private Type TypeMachine
'-----------
   No As String 'ลำดับ
   EQ_TYPE_CODE  As String  'รหัสประเภทเครื่องหมายเลขเครื่องจักรกล
   ORG_CODE_SCODE As String    'รหัสหน่วยงานEx. 51000   -> VB. 510-00
   DOH_NO As String    'หมายเลขเครื่องจักรกล
   Org_Name As String
   EQ_NAME As String    'ชื่อประเภทเครื่องจักรกล /ชื่อสมรรถนะ
   EQ_TYPE_NAME As String    'ชื่อประเภทเครื่องจักรกล
   EQ_CAP_NAME As String    'ชื่อสมรรถนะ
   EQ_MAKE_MODEL_NAME As String    'ยี่ห้อ/รุ่น
   CHASSIS_NUM As String    'หมายเลขคัชซีส์(ตัวรถ)
   ENGINE_NUM As String    'หมายเลขเครื่องยนต์
   PURCHASE_AMOUNT As String    'ราคาซื้อได้มา
   VALUE_CURRENT As String    'ราคาปัจจุบันตามสำนักงบฯ
   EQ_IND_ID As String    'ดัชนีสภาตามจน.
   SUM_AMOUNT As String
   FLAG_CAN_OPERATE_NAME As String    'ใช้งานได้/ไม่ได้
   DEFINE_WORK_YEAR As String    'อายุมาตรฐาน(ปี)
   REAL_LIFE As String    'ใช้งานมาแล้ว(ปี)
   ESTIMATE_VALUE As String    'ประเมินมูลค่าตามสภาพเป็นจริง(บาท)
   EXPENSE_LAST_YEAR As String
   RENT_LAST_YEAR As String
   UTL_LAST_YEAR As String
   REASON_DISPOSAL_NAME As String
   FLAG_CAN_OPERATE As String    ' Flag ใช้งานได้/ไม่ได้
   REPAIR_YEAR As String
   REPAIR_AMT As String
   FLAG_OFFICER_AFT As String  'ความเห็นคณะอนุกรรมการ
   PRESENT_VALUE As String
End Type

Private Type TypeTotal
   TOTAL_QTY As Long
   TOTAL_PURCHASE_AMOUNT As Double
   TOTAL_VALUE_CURRENT As Double
   TOTAL_ESTIMATE_VALUE As Double
   TOTAL_PRESENT_VALUE As Double
End Type

Private mTotal() As TypeTotal

Private mReport() As TypeMachine
Private Const CONST_COL_COUNT = 27
Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_EQ_NAME = 2
Private Const CONST_ORG_CODE_SCODE = 3
Private Const CONST_EQ_MAKE_MODEL_NAME = 4
Private Const CONST_CHASSIS_NUM = 5
Private Const CONST_ENGINE_NUM = 6
Private Const CONST_PURCHASE_AMOUNT = 7
Private Const CONST_VALUE_CURRENT = 8
Private Const CONST_SUM_AMOUNT = 9
Private Const CONST_EQ_IND_ID = 10
Private Const CONST_DEFINE_WORK_YEAR = 11
Private Const CONST_REAL_LIFE = 12
Private Const CONST_ESTIMATE_VALUE = 13
Private Const CONST_EXPENSE_LAST_YEAR = 14
Private Const CONST_RENT_LAST_YEAR = 15
Private Const CONST_UTL_LAST_YEAR = 16
Private Const CONST_REASON_DISPOSAL_NAME = 17
Private Const CONST_FLAG_CAN_OPERATE_NAME = 18
Private Const CONST_FLAG_CAN_OPERATE = 19
Private Const CONST_EQ_TYPE_NAME = 20
Private Const CONST_EQ_CAP_NAME = 21
Private Const CONST_ORG_NAME = 22
Private Const CONST_REPAIR_YEAR = 23
Private Const CONST_REPAIR_AMT = 24
Private Const CONST_FLAG_OFFICER_AFT = 25
Private Const CONST_PRESENT_VALUE = 26
 
'----------
Private lngTextHeight As Long
Private mDefineAge As String
Private Const CONST_MAX_ROW = 25

Private lngStartCurrentX As Double
Private lngStartCurrentY As Double

Private mblLastPage As Boolean


Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set mPara = New Collection
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

If Not mPara Is Nothing Then Set mPara = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
   Call mPara.Add(Item, Key)
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)

End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle

Dim i As Long
For i = 1 To mPara.count
    mPara.Remove i
Next
Set mPara = Nothing
Set mPara = New Collection

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean

End Function

Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

If mVSP Is Nothing Then GoTo BEFORE_EXIT
clsReport_Previews = preview_report(ErrCode)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(ErrCode As Long) As Boolean

End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
   Set mVSP = RHS
End Property

Private Sub SET_FormatPage()
On Error GoTo ErrHandle

With mVSP
   .PaperSize = pprA4
   .Orientation = orLandscape
   .MarginTop = G_MARGINTOP
   .MarginLeft = 350 'G_MARGINLEFT
   .MarginRight = 350 'G_MARGINRIGHT
   .MarginBottom = G_MARGINBOTTOM
   .TableBorder = tbNone


End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_FormatPage")
   Err.Raise gErrhandler.LastErrNo, "SET_FormatPage", gErrhandler.LastErrMsg
End Sub

Private Function preview_report(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long, iNoCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long

Dim in_SERVICE_OPTION As String, in_TIMES_NO As String
Dim in_BUDGET_YEAR As String, in_ORG_CODE_SCODE_FROM As String
Dim in_ORG_CODE_SCODE_TO As String, in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String, in_DISPOSAL_TYPE As String
Dim in_FLAG_BEF_AFT As String

Dim out_ORG_CODE_SCODE As String, out_DOH_NO As String
Dim out_EQ_TYPE_NAME As String, out_EQ_CAP_NAME As String
Dim out_EQ_MAKE_MODEL_NAME As String, out_CHASSIS_NUM As String
Dim out_ENGINE_NUM As String, out_EXPENSE_LAST_YEAR As String
Dim out_PURCHASE_AMOUNT As String, out_VALUE_CURRENT As String
Dim out_SUM_AMOUNT As String, out_RENT_LAST_YEAR As String
Dim out_EQ_IND_ID As String, out_DEFINE_WORK_YEAR As String
Dim out_REAL_LIFE As String, out_FLAG_CAN_OPERATE As String
Dim out_ESTIMATE_VALUE As String, out_UTL_LAST_YEAR As String
Dim out_REASON_DISPOSAL_NAME As String, out_ORG_NAME As String
Dim out_REPAIR_YEAR As String, out_REPAIR_AMT As String
Dim out_FLAG_OFFICER_AFT As String, out_PRESENT_VALUE As String


Dim lng_DOH_NO As Long, lng_EQ_NAME As Long, lng_ORG_CODE_SCODE As Long
Dim lng_EQ_MAKE_MODEL_NAME As Long, lng_CHASSIS_NUM As Long, lng_ENGINE_NUM As Long
Dim lng_PURCHASE_AMOUNT As Long, lng_VALUE_CURRENT As Long
Dim lng_SUM_AMOUNT As Long, lng_EQ_IND_ID As Long, lng_ORG_NAME As Long
Dim lng_DEFINE_WORK_YEAR As Long, lng_REAL_LIFE As Long, lng_FLAG_CAN_OPERATE_NAME As Long
Dim lng_ESTIMATE_VALUE As Long, lng_EXPENSE_LAST_YEAR As Long, lng_RENT_LAST_YEAR As Long
Dim lng_UTL_LAST_YEAR As Long, lng_REASON_DISPOSAL_NAME As Long, lng_EQ_TYPE_NAME As Long
Dim lng_EQ_CAP_NAME As Long, lng_FLAG_CAN_OPERATE As Long
Dim lng_REPAIR_YEAR As Long, lng_REPAIR_AMT As Long
Dim lng_FLAG_OFFICER_AFT As Long, lng_PRESENT_VALUE As Long

Dim mServiceName As String
Dim blnEOF As Boolean

preview_report = False
in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
in_TIMES_NO = Trim$(mPara("TIMES_NO"))
in_DISPOSAL_TYPE = Trim$(mPara("DISPOSAL_TYPE"))
in_ORG_CODE_SCODE_FROM = Format_OrgAddress(Trim$(mPara("ORG_CODE_FROM")), False)
in_ORG_CODE_SCODE_TO = Format_OrgAddress(Trim$(mPara("ORG_CODE_TO")), False)

in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
in_FLAG_BEF_AFT = Trim$(mPara("FLAG_BEF_AFT"))

If Trim$(mPara("TYPE")) = "TYPE_ORG" Then  ' หน่วยงาน
   in_SERVICE_OPTION = "1"
   
'   in_EQ_TYPE_CODE_FROM = ""
'   in_EQ_TYPE_CODE_TO = ""
'   in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
'   in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
Else
   in_SERVICE_OPTION = "2"
   
'   in_ORG_CODE_SCODE_FROM = ""
'   in_ORG_CODE_SCODE_TO = ""
'   in_ORG_CODE_SCODE_FROM = Format_OrgAddress(Trim$(mPara("ORG_CODE_FROM")), False)
'   in_ORG_CODE_SCODE_TO = Format_OrgAddress(Trim$(mPara("ORG_CODE_TO")), False)

End If

If Not GetDefineAge Then GoTo BEFORE_EXIT

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "TIMES_NO", in_TIMES_NO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_TYPE", in_DISPOSAL_TYPE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "FLAG_BEF_AFT", in_FLAG_BEF_AFT) Then GoTo BEFORE_EXIT

If in_ORG_CODE_SCODE_FROM <> Trim$(Replace(gConstOrgFormat, "-", "")) And in_ORG_CODE_SCODE_TO <> Trim$(Replace(gConstOrgFormat, "-", "")) Then
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_FROM", in_ORG_CODE_SCODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_TO", in_ORG_CODE_SCODE_TO) Then GoTo BEFORE_EXIT
End If

If in_EQ_TYPE_CODE_FROM <> "" And in_EQ_TYPE_CODE_TO <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
End If


mServiceName = "E8_RepEMSR806"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   'GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If


out_ORG_CODE_SCODE = SASDGetValue(gSaSc, rcode, "ORG_CODE_SCODE")
out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
out_EQ_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
out_EQ_MAKE_MODEL_NAME = SASDGetValue(gSaSc, rcode, "EQ_MAKE_MODEL_NAME")
out_CHASSIS_NUM = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
out_ENGINE_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_NUM")
out_EXPENSE_LAST_YEAR = SASDGetValue(gSaSc, rcode, "EXPENSE_LAST_YEAR")
out_PURCHASE_AMOUNT = SASDGetValue(gSaSc, rcode, "PURCHASE_AMOUNT")
out_VALUE_CURRENT = SASDGetValue(gSaSc, rcode, "VALUE_CURRENT")
out_SUM_AMOUNT = SASDGetValue(gSaSc, rcode, "SUM_AMOUNT")
out_RENT_LAST_YEAR = SASDGetValue(gSaSc, rcode, "RENT_LAST_YEAR")
out_EQ_IND_ID = SASDGetValue(gSaSc, rcode, "EQ_IND_ID")
out_DEFINE_WORK_YEAR = SASDGetValue(gSaSc, rcode, "DEFINE_WORK_YEAR")
out_REAL_LIFE = SASDGetValue(gSaSc, rcode, "REAL_LIFE")
out_FLAG_CAN_OPERATE = SASDGetValue(gSaSc, rcode, "FLAG_CAN_OPERATE")
out_ESTIMATE_VALUE = SASDGetValue(gSaSc, rcode, "ESTIMATE_VALUE")
out_UTL_LAST_YEAR = SASDGetValue(gSaSc, rcode, "UTL_LAST_YEAR")
out_REASON_DISPOSAL_NAME = SASDGetValue(gSaSc, rcode, "REASON_DISPOSAL_NAME")
out_REPAIR_YEAR = SASDGetValue(gSaSc, rcode, "REPAIR_YEAR")
out_REPAIR_AMT = SASDGetValue(gSaSc, rcode, "REPAIR_AMT")
out_FLAG_OFFICER_AFT = SASDGetValue(gSaSc, rcode, "FLAG_OFFICER_AFT")
out_PRESENT_VALUE = SASDGetValue(gSaSc, rcode, "PRESENT_VALUE")


lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
ReDim pData(CONST_COL_COUNT - 1) As String
ReDim mReport(1) As TypeMachine
ReDim mTotal(0) As TypeTotal

 lng_DOH_NO = 1: lng_EQ_NAME = 1: lng_ORG_CODE_SCODE = 1
 lng_EQ_MAKE_MODEL_NAME = 1: lng_CHASSIS_NUM = 1: lng_ENGINE_NUM = 1
 lng_PURCHASE_AMOUNT = 1: lng_VALUE_CURRENT = 1
 lng_SUM_AMOUNT = 1: lng_EQ_IND_ID = 1
 lng_DEFINE_WORK_YEAR = 1: lng_REAL_LIFE = 1: lng_FLAG_CAN_OPERATE_NAME = 1
 lng_ESTIMATE_VALUE = 1: lng_EXPENSE_LAST_YEAR = 1: lng_RENT_LAST_YEAR = 1
 lng_UTL_LAST_YEAR = 1: lng_REASON_DISPOSAL_NAME = 1: lng_EQ_TYPE_NAME = 1
 lng_EQ_CAP_NAME = 1: lng_FLAG_CAN_OPERATE = 1: lng_ORG_NAME = 1
 lng_REPAIR_YEAR = 1: lng_REPAIR_AMT = 1: lng_FLAG_OFFICER_AFT = 1
 lng_PRESENT_VALUE = 1

Call SET_FormatPage
mVSP.newlineSymbol = VSP_NEW_LINE
mVSP.TableSep = VSP_TABLE_SEP
mVSP.StartDoc
mVSP.FontName = G_FONTNAMEDETAIL
mVSP.FontSize = 12 'G_FONTSIZEDETAIL
mVSP.FontBold = G_FONTBOLDDETAIL

For i = 1 To lngRowCount

   pData(CONST_NO) = i
   pData(CONST_DOH_NO) = Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
   pData(CONST_DOH_NO) = IIf(pData(CONST_DOH_NO) <> "", Format_Machine(pData(CONST_DOH_NO), True), pData(CONST_DOH_NO))
   pData(CONST_EQ_TYPE_NAME) = GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF)
   pData(CONST_EQ_CAP_NAME) = GetParam(out_EQ_CAP_NAME, lng_EQ_CAP_NAME, blnEOF)
   pData(CONST_EQ_NAME) = pData(CONST_EQ_TYPE_NAME) & " " & pData(CONST_EQ_CAP_NAME)
   pData(CONST_ORG_CODE_SCODE) = Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF))
   pData(CONST_ORG_CODE_SCODE) = IIf(pData(CONST_ORG_CODE_SCODE) <> "", Format_OrgAddress(pData(CONST_ORG_CODE_SCODE), True), pData(CONST_ORG_CODE_SCODE))
   pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
   pData(CONST_EQ_MAKE_MODEL_NAME) = GetParam(out_EQ_MAKE_MODEL_NAME, lng_EQ_MAKE_MODEL_NAME, blnEOF)
   pData(CONST_CHASSIS_NUM) = GetParam(out_CHASSIS_NUM, lng_CHASSIS_NUM, blnEOF)
   pData(CONST_ENGINE_NUM) = GetParam(out_ENGINE_NUM, lng_ENGINE_NUM, blnEOF)
   'pData(CONST_TOTAL_METER) = GetParam(out_TOTAL_METER, lng_TOTAL_METER, blnEOF)
   pData(CONST_PURCHASE_AMOUNT) = Format_Number(GetParam(out_PURCHASE_AMOUNT, lng_PURCHASE_AMOUNT, blnEOF), 2, True)
   pData(CONST_VALUE_CURRENT) = Format_Number(GetParam(out_VALUE_CURRENT, lng_VALUE_CURRENT, blnEOF), 2, True)
   pData(CONST_SUM_AMOUNT) = Format_Number(GetParam(out_SUM_AMOUNT, lng_SUM_AMOUNT, blnEOF), 2, True)
   'pData(CONST_PER_REPAIR) = Format_Number(GetParam(out_PER_REPAIR, lng_PER_REPAIR, blnEOF), 2, True)
   pData(CONST_EQ_IND_ID) = GetParam(out_EQ_IND_ID, lng_EQ_IND_ID, blnEOF)
   pData(CONST_DEFINE_WORK_YEAR) = GetParam(out_DEFINE_WORK_YEAR, lng_DEFINE_WORK_YEAR, blnEOF)
   pData(CONST_REAL_LIFE) = GetParam(out_REAL_LIFE, lng_REAL_LIFE, blnEOF)
   pData(CONST_ESTIMATE_VALUE) = Format_Number(GetParam(out_ESTIMATE_VALUE, lng_ESTIMATE_VALUE, blnEOF), 2, True)
   pData(CONST_EXPENSE_LAST_YEAR) = Format_Number(GetParam(out_EXPENSE_LAST_YEAR, lng_EXPENSE_LAST_YEAR, blnEOF), 2, True)
   pData(CONST_RENT_LAST_YEAR) = Format_Number(GetParam(out_RENT_LAST_YEAR, lng_RENT_LAST_YEAR, blnEOF), 2, True)
   pData(CONST_UTL_LAST_YEAR) = Format_Number(GetParam(out_UTL_LAST_YEAR, lng_UTL_LAST_YEAR, blnEOF), 2, False)
   pData(CONST_REPAIR_YEAR) = GetParam(out_REPAIR_YEAR, lng_REPAIR_YEAR, blnEOF)
   pData(CONST_REPAIR_AMT) = Format_Number(GetParam(out_REPAIR_AMT, lng_REPAIR_AMT, blnEOF), 2, True)
   pData(CONST_FLAG_OFFICER_AFT) = GetParam(out_FLAG_OFFICER_AFT, lng_FLAG_OFFICER_AFT, blnEOF)
   pData(CONST_PRESENT_VALUE) = Format_Number(GetParam(out_PRESENT_VALUE, lng_PRESENT_VALUE, blnEOF), 2, True)
   
   pData(CONST_FLAG_CAN_OPERATE) = GetParam(out_FLAG_CAN_OPERATE, lng_FLAG_CAN_OPERATE, blnEOF)
   If Trim$(pData(CONST_FLAG_CAN_OPERATE)) = FLAG_Y Then
      pData(CONST_FLAG_CAN_OPERATE_NAME) = "ได้"
   ElseIf Trim$(pData(CONST_FLAG_CAN_OPERATE)) = FLAG_N Then
      pData(CONST_FLAG_CAN_OPERATE_NAME) = "ไม่ได้"
   Else
      pData(CONST_FLAG_CAN_OPERATE_NAME) = ""
   End If
 '---------
 '---------
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
      If Trim$(pData(CONST_ORG_CODE_SCODE)) <> Trim$(mReport(1).ORG_CODE_SCODE) Then
         iNoCount = 0
      End If
   Else  ' ประเภท
      If Trim$(Mid$(pData(CONST_DOH_NO), 1, 2)) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
         iNoCount = 0
      End If
   End If
   
   iNoCount = iNoCount + 1
   pData(CONST_NO) = iNoCount
  
   Call GetData(pData)
   Call PrintDetail(i)
Next
Call PrintTotal
mblLastPage = True
mVSP.EndDoc
Call PrintOverlayPageNo(mVSP, , mOverleyY)

preview_report = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   Err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Sub PrintDetail(ByVal Index As Long)
On Error GoTo ErrHandle
Dim sCaption As String
Dim sDetail As String
Dim sHeader As String
Dim StartY As Long
Dim lngMaxRow As Long

   'lngMaxRow = val(mVSP.CurrentPage) * val(CONST_MAX_ROW)
   
   'If Index > lngMaxRow Then   'check ว่า จำนวน record มากกว่าในแต่ละหน้าหรือยัง
   '   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   '   mVSP.NewPage
   'End If
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      ' หน่วยงาน
      sCaption = mReport(1).ORG_CODE_SCODE & " : " & mReport(1).Org_Name
   Else
      sCaption = mReport(1).EQ_TYPE_CODE & " : " & mReport(1).EQ_TYPE_NAME
   End If
   
   If Index = 1 Then  '  แถวแรก
      mVSP.FontBold = True
      StartY = mVSP.currentY
      Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||" & VSP_NEW_LINE, mCol, , , , , , True)
      lngTextHeight = 550
      mVSP.FontBold = False
   Else
      If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
         If Trim$(mReport(0).ORG_CODE_SCODE) <> Trim$(mReport(1).ORG_CODE_SCODE) Then
            If lngTextHeight + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
               mVSP.NewPage
            End If
            mVSP.FontBold = True
            Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||" & VSP_NEW_LINE, mCol, , , , , , True)
            mVSP.FontBold = False
         End If
      Else  ' ประเภท
         If Trim$(mReport(0).EQ_TYPE_CODE) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
            If lngTextHeight + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
               mVSP.NewPage
            End If
            mVSP.FontBold = True
            Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||" & VSP_NEW_LINE, mCol, , , , , , True)
            mVSP.FontBold = False
         End If
      End If
   End If

   sDetail = mReport(1).No & "|" & mReport(1).DOH_NO
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
      'sCaption = mReport(1).EQ_TYPE_NAME
      sCaption = ""
   Else 'ประเภทเครื่องจักร
      sCaption = "|" & mReport(1).ORG_CODE_SCODE
   End If

   sDetail = sDetail & sCaption & "|" & mReport(1).EQ_MAKE_MODEL_NAME & "|"
   sDetail = sDetail & Format_Number(mReport(1).PURCHASE_AMOUNT, 2, True) & "|" & Format_Number(mReport(1).VALUE_CURRENT, 2, True) & "|"
   sDetail = sDetail & Format_Number(mReport(1).SUM_AMOUNT, 2, True) & "|"
   sDetail = sDetail & mReport(1).EQ_IND_ID & "|" & mReport(1).DEFINE_WORK_YEAR & "|" & mReport(1).REAL_LIFE & "|"
   If Trim$(mReport(1).REPAIR_YEAR) <> "" Then
      sDetail = sDetail & mReport(1).REPAIR_YEAR & "|" & Format_Number(mReport(1).REPAIR_AMT, 2, True) & "|"
   Else
      sDetail = sDetail & mReport(1).REPAIR_YEAR & "|" & IIf(val(Format_Number(mReport(1).REPAIR_AMT, 2, False)) > 0, Format_Number(mReport(1).REPAIR_AMT, 2, True), "") & "|"
   End If

   If Trim$(mPara("OPINION")) = gConstOPINOIN_BEFORCE Then
      sDetail = sDetail & mReport(1).FLAG_CAN_OPERATE_NAME & "|" & Format_Number(mReport(1).ESTIMATE_VALUE, 2, True) & "|" & Format_Number(mReport(1).PRESENT_VALUE, 2, True) & "|" & CheckBoxYesNO(FLAG_N) & VSP_NEW_LINE
   Else
      sDetail = sDetail & mReport(1).FLAG_CAN_OPERATE_NAME & "|" & Format_Number(mReport(1).ESTIMATE_VALUE, 2, True) & "|" & Format_Number(mReport(1).PRESENT_VALUE, 2, True) & "|" & CheckBoxYesNO(mReport(1).FLAG_OFFICER_AFT) & VSP_NEW_LINE
   End If


   If lngTextHeight + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
      mVSP.NewPage
   End If
   Call AddTotal

   mVSP.StartTable
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
      Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE_ORG, sHeader, sDetail, mCol, , , , , , True)
      Call mVSP.TableCell("Wingdings", tcFontName, 1, 15)
      mVSP.EndTable
      
   Else 'ประเภทเครื่องจักร
      Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, sHeader, sDetail, mCol, , , , , , True)
      Call mVSP.TableCell("Wingdings", tcFontName, 1, 16)
      mVSP.EndTable
      
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Function CheckBoxYesNO(pFlag As String) As String
On Error GoTo ErrHandle
   
   If pFlag = FLAG_Y Then
      CheckBoxYesNO = BOXCHECKYES
   Else
      CheckBoxYesNO = BOXCHECKNO
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckBoxYesNO")
   Err.Raise gErrhandler.LastErrNo, "CheckBoxYesNO", gErrhandler.LastErrMsg
End Function

Private Sub AddTotal()
On Error GoTo ErrHandle

mTotal(0).TOTAL_QTY = mTotal(0).TOTAL_QTY + 1
mTotal(0).TOTAL_PURCHASE_AMOUNT = mTotal(0).TOTAL_PURCHASE_AMOUNT + val(Format_Number(mReport(1).PURCHASE_AMOUNT, 2, False))
mTotal(0).TOTAL_VALUE_CURRENT = mTotal(0).TOTAL_VALUE_CURRENT + val(Format_Number(mReport(1).VALUE_CURRENT, 2, False))
mTotal(0).TOTAL_ESTIMATE_VALUE = mTotal(0).TOTAL_ESTIMATE_VALUE + val(Format_Number(mReport(1).ESTIMATE_VALUE, 2, False))
mTotal(0).TOTAL_PRESENT_VALUE = mTotal(0).TOTAL_PRESENT_VALUE + val(Format_Number(mReport(1).PRESENT_VALUE, 2, False))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddTotal")
   Err.Raise gErrhandler.LastErrNo, "AddTotal", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTotal()
On Error GoTo ErrHandle
Dim sDetail As String
Dim sHeader As String
Dim blnFBold As Boolean

   
   blnFBold = mVSP.FontBold
   mVSP.FontBold = True
   
   sDetail = "รวมทั้งหมด "
   sDetail = sDetail & "|" & Format_Number(CStr(mTotal(0).TOTAL_QTY), 0, True)
   sDetail = sDetail & "  รายการ"
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
      'sDetail = sDetail & "|"
   Else  'รหัสประเภท
      sDetail = sDetail & "|"
   End If
   sDetail = sDetail & "|"
   sDetail = sDetail & "|" & Format_Number(CStr(mTotal(0).TOTAL_PURCHASE_AMOUNT), 2, True)
   sDetail = sDetail & "|" & Format_Number(CStr(mTotal(0).TOTAL_VALUE_CURRENT), 2, True)
   sDetail = sDetail & "|||||||"
   sDetail = sDetail & "|" & Format_Number(CStr(mTotal(0).TOTAL_ESTIMATE_VALUE), 2, True)
   sDetail = sDetail & "|" & Format_Number(CStr(mTotal(0).TOTAL_PRESENT_VALUE), 2, True)
   sDetail = sDetail & "|" & VSP_NEW_LINE
   
   If lngTextHeight + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
      mVSP.NewPage
   End If
   
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
      Call mVSP.AddTable(CONST_FORMAT_TOTAL_TABLE_ORG, sHeader, sDetail, mCol, , , , , , True)
   Else  'รหัสประเภท
      Call mVSP.AddTable(CONST_FORMAT_TOTAL_TABLE_EQ_TYPE, sHeader, sDetail, mCol, , , , , , True)
   End If
   
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY

   mVSP.FontBold = blnFBold

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub

Private Function GetDefineAge() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sYear As String
Dim sMsgThai As String
Dim mServiceName As String
GetDefineAge = False


sYear = Trim$(mPara("BUDGET_YEAR"))

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

mServiceName = "E8_GetDefineAge"
'rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT)
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   sMsgThai = "จำนวนเท่าของอายุการใช้งานมาตรฐาน" & vbNewLine & "กรุณากำหนดจำนวนเท่าของอายุการใช้งานมาตรฐานก่อน"
   Call GetResMsg(0, GetMsg(No_Data_Found, sMsgThai), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

mDefineAge = SASDGetValue(gSaSc, rcode, "DEFINE_AGE")

GetDefineAge = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDefineAge")
   Err.Raise gErrhandler.LastErrNo, "GetDefineAge", gErrhandler.LastErrMsg
End Function
Private Sub GetData(pData() As String)
On Error GoTo ErrHandle

   mReport(0).No = mReport(1).No
   mReport(0).EQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
   mReport(0).DOH_NO = mReport(1).DOH_NO
   mReport(0).EQ_NAME = mReport(1).EQ_NAME
   mReport(0).ORG_CODE_SCODE = mReport(1).ORG_CODE_SCODE
   mReport(0).Org_Name = mReport(1).Org_Name
   mReport(0).EQ_MAKE_MODEL_NAME = mReport(1).EQ_MAKE_MODEL_NAME
   mReport(0).CHASSIS_NUM = mReport(1).CHASSIS_NUM
   mReport(0).ENGINE_NUM = mReport(1).ENGINE_NUM
   mReport(0).SUM_AMOUNT = mReport(1).SUM_AMOUNT
   mReport(0).PURCHASE_AMOUNT = mReport(1).PURCHASE_AMOUNT
   mReport(0).VALUE_CURRENT = mReport(1).VALUE_CURRENT
   mReport(0).EXPENSE_LAST_YEAR = mReport(1).EXPENSE_LAST_YEAR
   mReport(0).RENT_LAST_YEAR = mReport(1).RENT_LAST_YEAR
   mReport(0).EQ_IND_ID = mReport(1).EQ_IND_ID
   mReport(0).DEFINE_WORK_YEAR = mReport(1).DEFINE_WORK_YEAR
   mReport(0).REAL_LIFE = mReport(1).REAL_LIFE
   mReport(0).FLAG_CAN_OPERATE_NAME = mReport(1).FLAG_CAN_OPERATE_NAME
   mReport(0).ESTIMATE_VALUE = mReport(1).ESTIMATE_VALUE
   mReport(0).UTL_LAST_YEAR = mReport(1).UTL_LAST_YEAR
   'mReport(0).REASON_DISPOSAL_NAME = mReport(1).REASON_DISPOSAL_NAME 'เฉพาะระงับ
   mReport(0).EQ_TYPE_NAME = mReport(1).EQ_TYPE_NAME
   mReport(0).EQ_CAP_NAME = mReport(1).EQ_CAP_NAME
   mReport(0).FLAG_CAN_OPERATE = mReport(1).FLAG_CAN_OPERATE
   mReport(0).REPAIR_AMT = mReport(1).REPAIR_AMT
   mReport(0).REPAIR_YEAR = mReport(1).REPAIR_YEAR
   mReport(0).FLAG_OFFICER_AFT = mReport(1).FLAG_OFFICER_AFT
   mReport(0).PRESENT_VALUE = mReport(1).PRESENT_VALUE

   mReport(1).No = pData(CONST_NO)
   mReport(1).EQ_TYPE_CODE = Mid$(pData(CONST_DOH_NO), 1, 2)
   mReport(1).DOH_NO = pData(CONST_DOH_NO)
   mReport(1).EQ_NAME = pData(CONST_EQ_NAME)
   mReport(1).ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   mReport(1).Org_Name = pData(CONST_ORG_NAME)
   mReport(1).EQ_MAKE_MODEL_NAME = pData(CONST_EQ_MAKE_MODEL_NAME)
   mReport(1).CHASSIS_NUM = pData(CONST_CHASSIS_NUM)
   mReport(1).ENGINE_NUM = pData(CONST_ENGINE_NUM)
   mReport(1).SUM_AMOUNT = pData(CONST_SUM_AMOUNT)
   mReport(1).PURCHASE_AMOUNT = pData(CONST_PURCHASE_AMOUNT)
   mReport(1).VALUE_CURRENT = pData(CONST_VALUE_CURRENT)
   mReport(1).EXPENSE_LAST_YEAR = pData(CONST_EXPENSE_LAST_YEAR)
   mReport(1).RENT_LAST_YEAR = pData(CONST_RENT_LAST_YEAR)
   mReport(1).EQ_IND_ID = pData(CONST_EQ_IND_ID)
   mReport(1).DEFINE_WORK_YEAR = pData(CONST_DEFINE_WORK_YEAR)
   mReport(1).REAL_LIFE = pData(CONST_REAL_LIFE)
   mReport(1).FLAG_CAN_OPERATE_NAME = pData(CONST_FLAG_CAN_OPERATE_NAME)
   mReport(1).ESTIMATE_VALUE = pData(CONST_ESTIMATE_VALUE)
   mReport(1).UTL_LAST_YEAR = pData(CONST_UTL_LAST_YEAR)
   'mReport(1).REASON_DISPOSAL_NAME = pData(CONST_REASON_DISPOSAL_NAME) 'เฉพาะระงับ
   mReport(1).EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
   mReport(1).EQ_CAP_NAME = pData(CONST_EQ_CAP_NAME)
   mReport(1).FLAG_CAN_OPERATE = pData(CONST_FLAG_CAN_OPERATE)
   mReport(1).REPAIR_AMT = pData(CONST_REPAIR_AMT)
   mReport(1).REPAIR_YEAR = pData(CONST_REPAIR_YEAR)
   mReport(1).FLAG_OFFICER_AFT = pData(CONST_FLAG_OFFICER_AFT)
   mReport(1).PRESENT_VALUE = pData(CONST_PRESENT_VALUE)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeaderReport()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption0 As String
Dim sCaption1 As String, sCaption2 As String
Dim sCaption3 As String, sCaption4 As String
Dim sCaption5 As String
Dim sHeader As String

If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ในเงินทุน
   sCaption0 = gBudgetEquipType.NonGov_Desc & "ค่าเครื่องจักรกลของกรมทางหลวง"
Else
   sCaption0 = gBudgetEquipType.Gov_Desc & "ค่าเครื่องจักรกลของกรมทางหลวง"
End If

If Trim$(mPara("OPINION")) = gConstOPINOIN_BEFORCE Then
   sCaption5 = "ก่อนเสนอคณะอนุกรรมการพิจารณา"
   If Trim$(mPara("DISPOSAL_TYPE")) = DISPOSAL_TYPE_NO_EXCEED Or Trim$(mPara("DISPOSAL_TYPE")) = DISPOSAL_TYPE_EXCEED Then
      sCaption1 = "บัญชีเครื่องจักรกลที่ควรจำหน่าย" & sCaption5 & " ปีงบประมาณ " & mPara("BUDGET_YEAR")
   Else
      sCaption1 = "บัญชีเครื่องจักรกลที่ควรระงับจำหน่าย" & sCaption5 & " ปีงบประมาณ " & mPara("BUDGET_YEAR")
   End If
Else
   sCaption5 = "ผ่านการพิจารณาจากคณะอนุกรรมการ"
   If Trim$(mPara("DISPOSAL_TYPE")) = DISPOSAL_TYPE_NO_EXCEED Or Trim$(mPara("DISPOSAL_TYPE")) = DISPOSAL_TYPE_EXCEED Then
      sCaption1 = "บัญชีเครื่องจักรกลที่ควรจำหน่าย" & sCaption5 & " ครั้งที่ " & mPara("TIMES_NO") & "/" & mPara("BUDGET_YEAR")
   Else
      sCaption1 = "บัญชีเครื่องจักรกลที่ควรระงับจำหน่าย" & sCaption5 & " ครั้งที่ " & mPara("TIMES_NO") & "/" & mPara("BUDGET_YEAR")
   End If
End If




sCaption2 = "หน้าที่ " & mVSP.CurrentPage
If Trim$(mPara("DISPOSAL_TYPE")) = DISPOSAL_TYPE_NO_EXCEED Then
   sCaption3 = "เครื่องจักรกลที่มีอายุการใช้งานไม่เกิน  " & mDefineAge & " เท่าของอายุใช้งานมาตรฐาน"
ElseIf Trim$(mPara("DISPOSAL_TYPE")) = DISPOSAL_TYPE_EXCEED Then
   sCaption3 = "เครื่องจักรกลที่มีอายุการใช้งานเกิน  " & mDefineAge & " เท่าของอายุใช้งานมาตรฐาน"
ElseIf Trim$(mPara("DISPOSAL_TYPE")) = DISPOSAL_TYPE_HOLD Then
   sCaption3 = ""
End If

sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")

With mVSP
      
     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder
     
      mOverleyY = .currentY
      Call PrintHeaderGlobal(mVSP, sCaption1, sCaption3, GetServerUserDate(True), , , , "<28|^44|>28" & VSP_NEW_LINE)
      
'     .FontName = G_FONTNAMETOP
'     .FontSize = G_FONTSIZETOP  ' 16
'     .TableBorder = tbNone
'
'     '=================  New Line ==================
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption0 & vbCrLf
'     '=================  New Line ==================
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption1
'     .FontSize = G_FONTSIZEHEADER  '14
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption2 & vbCrLf
'     '=================  New Line ==================
'     .FontSize = G_FONTSIZETOP  ' 16
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption3
'     .FontSize = G_FONTSIZEHEADER  '14
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption4 & vbCrLf
      
      'Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "||;", mCol, , , , , , True)
      
     .FontSize = lngFSize
     .FontBold = blnFBold
     .TableBorder = tblBorder

End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderCondition()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String, sCaption3 As String
Dim sHeader As String
Dim sFlag As Boolean

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   
   .TableBorder = tbNone
   .FontSize = G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
      .TableBorder = tbNone
   If Trim$(mPara("ORG_CODE_FROM")) <> "___-__" Then
      sCaption1 = "เงื่อนไข : ศูนย์เครื่องจักรกล จาก : " & Trim$(mPara("ORG_CODE_FROM")) & " : " & Trim$(mPara("ORG_NAME_FROM"))
      sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("ORG_CODE_TO")) & " : " & Trim$(mPara("ORG_NAME_TO"))
      sFlag = True
   End If
   If sFlag = True Then
      sCaption2 = "            "
   Else
   sCaption2 = "เงื่อนไข"
   End If
   
   If Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "" Then
      sCaption2 = sCaption2 & " : รหัสประเภทเครื่องจักรกล จาก : " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & " : " & Trim$(mPara("EQ_TYPE_NAME_FROM"))
      sCaption2 = sCaption2 & " ถึง " & Trim$(mPara("EQ_TYPE_CODE_TO")) & " : " & Trim$(mPara("EQ_TYPE_NAME_TO"))
   End If
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      sCaption3 = "แบ่งตาม : ศูนย์เครื่องจักรกล"
   Else
      sCaption3 = "แบ่งตาม : รหัสประเภทเครื่องจักรกล"
   End If
   
   If sFlag = True Then
      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption1 & "||" & VSP_NEW_LINE, mCol, , , , , , True)
   End If
   If Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "" Then Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption2 & "||" & VSP_NEW_LINE, mCol, , , , , , True)
   Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption3 & "||" & VSP_NEW_LINE, mCol, , , , , , True)
   
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder

End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderCondition")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderCondition", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sHeader As String
Dim lngstartY As Double, lngstartY_2 As Double
Dim lngLineSpacing As Long
Dim aSplit As Variant
Dim i As Long

With mVSP
   
   
    lngFSize = .FontSize
    blnFBold = .FontBold
    tblBorder = .TableBorder
    
   .FontName = G_FONTNAMEHEADER
   .FontSize = 12 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
    lngstartY = .currentY
   
  
   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.PageWidth - mVSP.MarginRight, lngstartY
   
   Dim sCaption1 As String
   Dim sCaption2 As String
   Dim sCaption3 As String
   Dim sCaption4 As String

   sCaption1 = "ลำ|หมายเลข|"
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      ' เรียงตามหน่วยงาน
      'sCaption = sCaption & "ประเภท|"
   Else
      ' เรียงตามประเภท
      sCaption1 = sCaption1 & "หน่วยงาน|"
   End If
   
   sCaption2 = "ดับ|เครื่องจักรกล|"
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      ' เรียงตามหน่วยงาน
      'sCaption2 = sCaption2 & "เครื่องจักรกล|"
   Else
      ' เรียงตามประเภท
      sCaption2 = sCaption2 & "|"
   End If
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      ' เรียงตามหน่วยงาน
      sCaption3 = "ที่||"
      sCaption4 = "||"
   Else
      ' เรียงตามประเภท
      sCaption3 = "ที่|||"
      sCaption4 = "|||"
   End If
   
      
   
   sCaption1 = sCaption1 & "ยี่ห้อ/รุ่น|ราคาซื้อ|ราคา|ประเมิน|ดัชนี|อายุ|ใช้งาน|ค่าซ่อมครั้งสุดท้าย|สามารถ|ราคาประเมินมูลค่า|อนุกรรมการ" & VSP_NEW_LINE
   sCaption2 = sCaption2 & "(MODEL)|หรือได้มา|ปัจจุบัน|ค่าซ่อม|สภาพ|มาตร|มาแล้ว||ปฏิบัติ|ตามสภาพเป็นจริง|พิจารณา" & VSP_NEW_LINE
   sCaption3 = sCaption3 & "|(บาท)|ตามดัชนี|(บาท)|ตาม|ฐาน|(ปี)|ปี|(บาท)|งานได้/|กรรมการสอบ|อนุกรรมการ|" & VSP_NEW_LINE
   sCaption4 = sCaption4 & "||(บาท)||จน.|(ปี)||||ไม่ได้|||" & VSP_NEW_LINE
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      ' เรียงตามหน่วยงาน
      Call .AddTable(CONST_FORMAT_HEADER_TABLE_ORG_1, sHeader, sCaption1, mCol, , , , , False, True)
      Call .AddTable(CONST_FORMAT_HEADER_TABLE_ORG_1, sHeader, sCaption2, mCol, , , , , False, True)
      lngstartY_2 = .currentY
      Call .AddTable(CONST_FORMAT_HEADER_TABLE_ORG_2, sHeader, sCaption3, mCol, , , , , False, True)
      Call .AddTable(CONST_FORMAT_HEADER_TABLE_ORG_2, sHeader, sCaption4, mCol, , , , , False, True)
      .DrawLine .MarginLeft + mCol(8), lngstartY_2, .MarginLeft + mCol(10), lngstartY_2
      .DrawLine .MarginLeft + mCol(11), lngstartY_2, .MarginLeft + mCol(13), lngstartY_2
      .DrawLine .MarginLeft + mCol(9), lngstartY_2, .MarginLeft + mCol(9), .currentY
      .DrawLine .MarginLeft + mCol(12), lngstartY_2, .MarginLeft + mCol(12), .currentY
   Else
      ' เรียงตามประเภท
      Call .AddTable(CONST_FORMAT_HEADER_TABLE_EQ_TYPE_1, sHeader, sCaption1, mCol, , , , , False, True)
      Call .AddTable(CONST_FORMAT_HEADER_TABLE_EQ_TYPE_1, sHeader, sCaption2, mCol, , , , , False, True)
      lngstartY_2 = .currentY
      Call .AddTable(CONST_FORMAT_HEADER_TABLE_EQ_TYPE_2, sHeader, sCaption3, mCol, , , , , False, True)
      Call .AddTable(CONST_FORMAT_HEADER_TABLE_EQ_TYPE_2, sHeader, sCaption4, mCol, , , , , False, True)
      .DrawLine .MarginLeft + mCol(9), lngstartY_2, .MarginLeft + mCol(11), lngstartY_2
      .DrawLine .MarginLeft + mCol(12), lngstartY_2, .MarginLeft + mCol(14), lngstartY_2
      .DrawLine .MarginLeft + mCol(10), lngstartY_2, .MarginLeft + mCol(10), .currentY
      .DrawLine .MarginLeft + mCol(13), lngstartY_2, .MarginLeft + mCol(13), .currentY
   End If
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      ' เรียงตามหน่วยงาน
      aSplit = Split(CONST_FORMAT_HEADER_TABLE_ORG_2, "|")
   Else
      ' เรียงตามประเภท
      aSplit = Split(CONST_FORMAT_HEADER_TABLE_EQ_TYPE_2, "|")
   End If
   
   For i = 0 To UBound(aSplit) + 1
      If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
         ' เรียงตามหน่วยงาน
         Select Case i
         Case 10, 13
         Case Else
            Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_HEADER_TABLE_ORG_2, i + 1, lngstartY, .currentY)
         End Select
      Else
         ' เรียงตามประเภท
         Select Case i
         Case 11, 14
         Case Else
            Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_HEADER_TABLE_EQ_TYPE_2, i + 1, lngstartY, .currentY)
         End Select
      End If
   Next
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder
   
End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub


Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   
   
   If mblLastPage = True Then
      mVSP.CancelPrintFile = False
   Else
      mVSP.CancelPrintFile = True
   End If
   
   Call PrintFooter
   
   mVSP.CancelPrintFile = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg

End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle


If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
   If mVSP.SaveFile Then
      If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If
Else
   lngStartCurrentX = mVSP.currentX
   lngStartCurrentY = mVSP.currentY
   
End If

mVSP.currentX = lngStartCurrentX
mVSP.currentY = lngStartCurrentY

If Not mCancelPrintHeaderReport Then
   Call PrintHeaderReport
   Call PrintHeaderCondition
End If

If Not mCancelPrintHeaderTable Then
   Call PrintHeaderTable
'   Call PrintFooter
End If

If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooter()
Dim yy As String
Dim XX As String
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

   With mVSP
   
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMEBOTTOM
      .FontSize = G_FONTSIZEBOTTOM
      .FontBold = G_FONTBOLDBOTTOM
   
    '  yy = mVSP.currentY
    '  XX = mVSP.currentX
      .currentX = mVSP.MarginLeft
      '.currentY = mVSP.PageHeight - (mVSP.MarginBottom + lngTextHeight)
      .currentY = mVSP.PageHeight - mVSP.MarginBottom
       
      .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      .TextAlign = taLeftMiddle
   If Trim$(mPara("DISPOSAL_TYPE")) = DISPOSAL_TYPE_NO_EXCEED Then
      .Text = "รหัสรายงาน : " & "EMSR806"
   ElseIf Trim$(mPara("DISPOSAL_TYPE")) = DISPOSAL_TYPE_EXCEED Then
      .Text = "รหัสรายงาน : " & "EMSR807"
   Else
      .Text = "รหัสรายงาน : " & "EMSR808"
   End If
      
      .TextAlign = taCenterMiddle
      .Text = "กรมทางหลวง"
      .TextAlign = taRightMiddle
      .Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
    '  .currentX = XX
    '  .currentY = yy
      
      .FontSize = lngFSize
      .FontBold = blnFBold
      .TableBorder = tblBorder
      
   End With
   
   
End Sub

