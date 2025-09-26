VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR801_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR801"
Private Const SCREEN_ID As String = "EMSR801"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean

Private Const CONST_FORMAT_HEADER_REPORT = "<80|^10|>10" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE = "^2|^6|^8|^10|^5|^5|^6|^6|^6|^6|^5|^2|^2|^2|^2|^5|^5|^2|^2" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = "^2|^6|^8|<10|^5|^5|>6|>6|>6|>6|>5|^2|^2|^2|^2|>5|>5|^2|^2" & VSP_NEW_LINE

Private Type TypeMachine

   No As String    'ลำดับ
   EQ_TYPE_CODE  As String  'รหัสประเภทเครื่องหมายเลขเครื่องจักรกล
   DOH_NO As String    'หมายเลขเครื่องจักรกล
   EQ_NAME As String    'ชื่อประเภทเครื่องจักรกล /ชื่อสมรรถนะ
   ORG_CODE_SCODE As String    'รหัสหน่วยงานEx. 51000   -> VB. 510-00
   Org_Name As String
   EQ_MAKE_MODEL_NAME As String    'ยี่ห้อ/รุ่น
   CHASSIS_NUM As String    'หมายเลขคัชซีส์(ตัวรถ)
   ENGINE_NUM As String    'หมายเลขเครื่องยนต์
   SUM_AMOUNT As String    'มิเตอร์สะสม
   PURCHASE_AMOUNT As String    'ราคาซื้อได้มา
   EQUIP_VALUE As String    'ราคาปัจจุบันตามสำนักงบฯ
   VALUE_CURRENT As String     'ราคาปัจจุบันตามดัชนีราคาผู้บริโภค
   PER_REPAIR As String    'ค่าซ่อมเป็น % ของดัชนีราคาผู้บริโภค
   EQ_IND_ID As String    'ดัชนีสภาตามจน.
   DEFINE_WORK_YEAR As String    'อายุมาตรฐาน(ปี)
   REAL_LIFE As String    'ใช้งานมาแล้ว(ปี)
   FLAG_CAN_OPERATE_NAME As String    'ใช้งานได้/ไม่ได้
   ESTIMATE_VALUE As String    'ประเมินมูลค่าตามสภาพเป็นจริง(บาท)
   PER_VALUE As String    'ประเมินมูลค่าเป็น % ของราคาปัจจุบันตามดัชนีราคาผู้บริโภค
   EXCEED As String    'จำนวนเท่า
   PLAN_YEAR As String    'แผนการจัดหาเครื่องจักรทดแทน(ปี)
   LAST_REPAIR As String    'ซ่อมใหญ่ครั้งสุดท้าย(ปี)
   EQ_TYPE_NAME As String    'ชื่อประเภทเครื่องจักรกล
   EQ_CAP_NAME As String    'ชื่อสมรรถนะ
   FLAG_CAN_OPERATE As String    ' Flag ใช้งานได้/ไม่ได้

End Type

Private mReport() As TypeMachine

Private Const CONST_COL_COUNT = 25
Private Const CONST_NO = 0 'หมายเลขเครื่องจักรกล
Private Const CONST_DOH_NO = 1 'หมายเลขเครื่องจักรกล
Private Const CONST_EQ_NAME = 2 'ชื่อประเภทเครื่องจักรกล /ชื่อสมรรถนะ
Private Const CONST_ORG_CODE_SCODE = 3 'รหัสหน่วยงานEx. 51000   -> VB. 510-00
Private Const CONST_ORG_NAME = 4
Private Const CONST_EQ_MAKE_MODEL_NAME = 5 'ยี่ห้อ/รุ่น
Private Const CONST_CHASSIS_NUM = 6 'หมายเลขคัชซีส์(ตัวรถ)
Private Const CONST_ENGINE_NUM = 7 'หมายเลขเครื่องยนต์
Private Const CONST_SUM_AMOUNT = 8 'มิเตอร์สะสม
Private Const CONST_PURCHASE_AMOUNT = 9 'ราคาซื้อได้มา
Private Const CONST_EQUIP_VALUE = 10 'ราคาปัจจุบันตามสำนักงบฯ
Private Const CONST_VALUE_CURRENT = 11  'ราคาปัจจุบันตามดัชนีราคาผู้บริโภค
Private Const CONST_PER_REPAIR = 12 'ค่าซ่อมเป็น % ของดัชนีราคาผู้บริโภค
Private Const CONST_EQ_IND_ID = 13 'ดัชนีสภาตามจน.
Private Const CONST_DEFINE_WORK_YEAR = 14 'อายุมาตรฐาน(ปี)
Private Const CONST_REAL_LIFE = 15 'ใช้งานมาแล้ว(ปี)
Private Const CONST_FLAG_CAN_OPERATE_NAME = 16 'ใช้งานได้/ไม่ได้
Private Const CONST_ESTIMATE_VALUE = 17 'ประเมินมูลค่าตามสภาพเป็นจริง(บาท)
Private Const CONST_PER_VALUE = 18 'ประเมินมูลค่าเป็น % ของราคาปัจจุบันตามดัชนีราคาผู้บริโภค
Private Const CONST_EXCEED = 19 'จำนวนเท่า
Private Const CONST_PLAN_YEAR = 20 'แผนการจัดหาเครื่องจักรทดแทน(ปี)
Private Const CONST_LAST_REPAIR = 21 'ซ่อมใหญ่ครั้งสุดท้าย(ปี)
Private Const CONST_EQ_TYPE_NAME = 22 'ชื่อประเภทเครื่องจักรกล
Private Const CONST_EQ_CAP_NAME = 23 'ชื่อสมรรถนะ
Private Const CONST_FLAG_CAN_OPERATE = 24 ' Flag ใช้งานได้/ไม่ได้

Private lngTextHeight As Long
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

   '.PaperSize = pprFanfoldUS
   .PaperSize = pprUser
   .PaperWidth = G_PAPER_WIDTH          '20160   '14
   .PaperHeight = G_PAPER_HEIGHT      '15840  '11
   .Orientation = orPortrait
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .MarginLeft = G_LETTER_MARGINLEFT
   .MarginRight = G_LETTER_MARGINRIGHT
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
Dim in_SERVICE_OPTION As String, in_DOC_NO As String
Dim in_BUDGET_YEAR As String, in_ORG_CODE_SCODE_FROM As String
Dim in_ORG_CODE_SCODE_TO As String, in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String, in_FLAG_EXCEED As String
Dim out_ORG_CODE_SCODE As String, out_DOH_NO As String
Dim out_EQ_TYPE_NAME As String, out_EQ_CAP_NAME As String
Dim out_EQ_MAKE_MODEL_NAME As String, out_CHASSIS_NUM As String
Dim out_ENGINE_NUM As String, out_SUM_AMOUNT As String
Dim out_PURCHASE_AMOUNT As String, out_EQUIP_VALUE As String
Dim out_VALUE_CURRENT As String, out_PER_REPAIR As String
Dim out_EQ_IND_ID As String, out_DEFINE_WORK_YEAR As String
Dim out_REAL_LIFE As String, out_FLAG_CAN_OPERATE As String
Dim out_ESTIMATE_VALUE As String, out_PER_VALUE As String
Dim out_EXCEED As String, out_PLAN_YEAR As String
Dim out_LAST_REPAIR As String, out_ORG_NAME As String

Dim lng_DOH_NO As Long, lng_EQ_NAME As Long, lng_ORG_CODE_SCODE As Long
Dim lng_EQ_MAKE_MODEL_NAME As Long, lng_CHASSIS_NUM As Long, lng_ENGINE_NUM As Long
Dim lng_SUM_AMOUNT As Long, lng_PURCHASE_AMOUNT As Long, lng_EQUIP_VALUE As Long
Dim lng_VALUE_CURRENT As Long, lng_PER_REPAIR As Long, lng_EQ_IND_ID As Long
Dim lng_DEFINE_WORK_YEAR As Long, lng_REAL_LIFE As Long, lng_FLAG_CAN_OPERATE_NAME As Long
Dim lng_ESTIMATE_VALUE As Long, lng_PER_VALUE As Long, lng_EXCEED As Long
Dim lng_PLAN_YEAR As Long, lng_LAST_REPAIR As Long, lng_EQ_TYPE_NAME As Long
Dim lng_EQ_CAP_NAME As Long, lng_FLAG_CAN_OPERATE As Long, lng_ORG_NAME As Long

Dim mServiceName As String
Dim blnEOF As Boolean

preview_report = False
in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
If Trim$(mPara("TYPE")) = "TYPE_ORG" Then  ' หน่วยงาน
   in_SERVICE_OPTION = "1"
   'SPLERK MOD in_ORG_CODE_SCODE_FROM = Format_OrgAddress(Trim$(mPara("ORG_CODE_FROM")), False)
   'in_ORG_CODE_SCODE_TO = Format_OrgAddress(Trim$(mPara("ORG_CODE_TO")), False)
   in_EQ_TYPE_CODE_FROM = ""
   in_EQ_TYPE_CODE_TO = ""
Else
   in_SERVICE_OPTION = "2"
   'SPLERK MODin_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
   'in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
   in_ORG_CODE_SCODE_FROM = ""
   in_ORG_CODE_SCODE_TO = ""
End If

in_DOC_NO = ""
in_FLAG_EXCEED = ""

in_ORG_CODE_SCODE_FROM = Format_OrgAddress(Trim$(mPara("ORG_CODE_FROM")), False)
in_ORG_CODE_SCODE_TO = Format_OrgAddress(Trim$(mPara("ORG_CODE_TO")), False)
in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT

If in_DOC_NO <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
End If

If in_ORG_CODE_SCODE_FROM <> "" And in_ORG_CODE_SCODE_TO <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_FROM", in_ORG_CODE_SCODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_TO", in_ORG_CODE_SCODE_TO) Then GoTo BEFORE_EXIT
End If

If in_EQ_TYPE_CODE_FROM <> "" And in_EQ_TYPE_CODE_TO <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
End If

If in_FLAG_EXCEED <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "FLAG_EXCEED", in_FLAG_EXCEED) Then GoTo BEFORE_EXIT
End If

mServiceName = "E8_RepEMSR801"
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
out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
out_EQ_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
out_EQ_MAKE_MODEL_NAME = SASDGetValue(gSaSc, rcode, "EQ_MAKE_MODEL_NAME")
out_CHASSIS_NUM = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
out_ENGINE_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_NUM")
out_SUM_AMOUNT = SASDGetValue(gSaSc, rcode, "SUM_AMOUNT")
out_PURCHASE_AMOUNT = SASDGetValue(gSaSc, rcode, "PURCHASE_AMOUNT")
out_EQUIP_VALUE = SASDGetValue(gSaSc, rcode, "EQUIP_VALUE")
out_VALUE_CURRENT = SASDGetValue(gSaSc, rcode, "VALUE_CURRENT")
out_PER_REPAIR = SASDGetValue(gSaSc, rcode, "PER_REPAIR")
out_EQ_IND_ID = SASDGetValue(gSaSc, rcode, "EQ_IND_ID")
out_DEFINE_WORK_YEAR = SASDGetValue(gSaSc, rcode, "DEFINE_WORK_YEAR")
out_REAL_LIFE = SASDGetValue(gSaSc, rcode, "REAL_LIFE")
out_FLAG_CAN_OPERATE = SASDGetValue(gSaSc, rcode, "FLAG_CAN_OPERATE")
out_ESTIMATE_VALUE = SASDGetValue(gSaSc, rcode, "ESTIMATE_VALUE")
out_PER_VALUE = SASDGetValue(gSaSc, rcode, "PER_VALUE")
out_EXCEED = SASDGetValue(gSaSc, rcode, "EXCEED")
out_PLAN_YEAR = SASDGetValue(gSaSc, rcode, "PLAN_YEAR")
out_LAST_REPAIR = SASDGetValue(gSaSc, rcode, "LAST_REPAIR")


lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
ReDim pData(CONST_COL_COUNT - 1) As String
ReDim mReport(1) As TypeMachine

lng_DOH_NO = 1: lng_EQ_NAME = 1: lng_ORG_CODE_SCODE = 1
lng_EQ_MAKE_MODEL_NAME = 1: lng_CHASSIS_NUM = 1: lng_ENGINE_NUM = 1
lng_SUM_AMOUNT = 1: lng_PURCHASE_AMOUNT = 1: lng_EQUIP_VALUE = 1
lng_VALUE_CURRENT = 1: lng_PER_REPAIR = 1: lng_EQ_IND_ID = 1
lng_DEFINE_WORK_YEAR = 1: lng_REAL_LIFE = 1: lng_FLAG_CAN_OPERATE_NAME = 1
lng_ESTIMATE_VALUE = 1: lng_PER_VALUE = 1: lng_EXCEED = 1
lng_PLAN_YEAR = 1: lng_LAST_REPAIR = 1: lng_EQ_TYPE_NAME = 1
lng_EQ_CAP_NAME = 1: lng_FLAG_CAN_OPERATE = 1: lng_ORG_NAME = 1

Call SET_FormatPage
mVSP.newlineSymbol = VSP_NEW_LINE
mVSP.TableSep = VSP_TABLE_SEP
mVSP.StartDoc
mVSP.FontName = G_FONTNAMEDETAIL
mVSP.FontSize = 11 'G_FONTSIZEDETAIL
mVSP.FontBold = G_FONTBOLDDETAIL


For i = 1 To lngRowCount
   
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
   pData(CONST_SUM_AMOUNT) = Format_Number(GetParam(out_SUM_AMOUNT, lng_SUM_AMOUNT, blnEOF), 2, True)
   pData(CONST_PURCHASE_AMOUNT) = Format_Number(GetParam(out_PURCHASE_AMOUNT, lng_PURCHASE_AMOUNT, blnEOF), 2, True)
   pData(CONST_EQUIP_VALUE) = Format_Number(GetParam(out_EQUIP_VALUE, lng_EQUIP_VALUE, blnEOF), 2, True)
   pData(CONST_VALUE_CURRENT) = Format_Number(GetParam(out_VALUE_CURRENT, lng_VALUE_CURRENT, blnEOF), 2, True)
   pData(CONST_PER_REPAIR) = Format_Number(GetParam(out_PER_REPAIR, lng_PER_REPAIR, blnEOF), 2, True)
   pData(CONST_EQ_IND_ID) = GetParam(out_EQ_IND_ID, lng_EQ_IND_ID, blnEOF)
   pData(CONST_DEFINE_WORK_YEAR) = GetParam(out_DEFINE_WORK_YEAR, lng_DEFINE_WORK_YEAR, blnEOF)
   pData(CONST_REAL_LIFE) = GetParam(out_REAL_LIFE, lng_REAL_LIFE, blnEOF)
   pData(CONST_FLAG_CAN_OPERATE) = GetParam(out_FLAG_CAN_OPERATE, lng_FLAG_CAN_OPERATE, blnEOF)
   If Trim$(pData(CONST_FLAG_CAN_OPERATE)) = FLAG_Y Then
      pData(CONST_FLAG_CAN_OPERATE_NAME) = "ได้"
   ElseIf Trim$(pData(CONST_FLAG_CAN_OPERATE)) = FLAG_N Then
      pData(CONST_FLAG_CAN_OPERATE_NAME) = "ไม่ได้"
   Else
      pData(CONST_FLAG_CAN_OPERATE_NAME) = ""
   End If
   pData(CONST_ESTIMATE_VALUE) = Format_Number(GetParam(out_ESTIMATE_VALUE, lng_ESTIMATE_VALUE, blnEOF), 2, True)
   pData(CONST_PER_VALUE) = Format_Number(GetParam(out_PER_VALUE, lng_PER_VALUE, blnEOF), 2, False)
   pData(CONST_EXCEED) = Format_Number(GetParam(out_EXCEED, lng_EXCEED, blnEOF), 1, False)
   pData(CONST_PLAN_YEAR) = GetParam(out_PLAN_YEAR, lng_PLAN_YEAR, blnEOF)
   pData(CONST_LAST_REPAIR) = GetParam(out_LAST_REPAIR, lng_LAST_REPAIR, blnEOF)
   
   
   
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
'Call PrintFooter
mblLastPage = True
mVSP.EndDoc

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

If Trim$(mPara("TYPE")) = "TYPE_ORG" Then  ' หน่วยงาน
   sCaption = mReport(1).ORG_CODE_SCODE & " : " & mReport(1).Org_Name
Else
   sCaption = mReport(1).EQ_TYPE_CODE & " : " & mReport(1).EQ_TYPE_NAME
End If

If Index = 1 Then  '  แถวแรก
   mVSP.FontBold = True
   StartY = mVSP.currentY
   Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||" & VSP_NEW_LINE, mCol)
   lngTextHeight = mVSP.currentY - StartY   ' เก็บความสูงของ text
   mVSP.FontBold = False
Else
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
      If Trim$(mReport(0).ORG_CODE_SCODE) <> Trim$(mReport(1).ORG_CODE_SCODE) Then
         mVSP.FontBold = True
         Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||" & VSP_NEW_LINE, mCol, , , , , , True)
         mVSP.FontBold = False
      End If
   Else  ' ประเภท
      If Trim$(mReport(0).EQ_TYPE_CODE) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
         mVSP.FontBold = True
         Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||" & VSP_NEW_LINE, mCol, , , , , , True)
         mVSP.FontBold = False
      End If
   
   End If
   
End If

sDetail = mReport(1).No & "|" & mReport(1).DOH_NO
If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
   sCaption = mReport(1).EQ_TYPE_NAME
Else
   sCaption = mReport(1).Org_Name
End If
sDetail = sDetail & "|" & sCaption & "|" & mReport(1).EQ_MAKE_MODEL_NAME & "|"
sDetail = sDetail & mReport(1).CHASSIS_NUM & "|" & mReport(1).ENGINE_NUM & "|" & Format_Number(mReport(1).SUM_AMOUNT, 2, True) & "|"
sDetail = sDetail & Format_Number(mReport(1).PURCHASE_AMOUNT, 2, True) & "|" & Format_Number(mReport(1).EQUIP_VALUE, 2, True) & "|"
sDetail = sDetail & Format_Number(mReport(1).VALUE_CURRENT, 2, True) & "|" & mReport(1).PER_REPAIR & "|"
sDetail = sDetail & mReport(1).EQ_IND_ID & "|" & mReport(1).DEFINE_WORK_YEAR & "|" & mReport(1).REAL_LIFE & "|"
sDetail = sDetail & mReport(1).FLAG_CAN_OPERATE_NAME & "|" & Format_Number(mReport(1).ESTIMATE_VALUE, 2, True) & "|"
sDetail = sDetail & mReport(1).PER_VALUE & "|" & mReport(1).EXCEED & "|" & VSP_NEW_LINE

If (lngTextHeight * 3) + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
   If mVSP.SaveFile Then
     If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If
'   Call PrintFooter
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
   mVSP.NewPage
End If

Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, sHeader, sDetail, mCol, , , , , , True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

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
   mReport(0).EQUIP_VALUE = mReport(1).EQUIP_VALUE
   mReport(0).VALUE_CURRENT = mReport(1).VALUE_CURRENT
   mReport(0).PER_REPAIR = mReport(1).PER_REPAIR
   mReport(0).EQ_IND_ID = mReport(1).EQ_IND_ID
   mReport(0).DEFINE_WORK_YEAR = mReport(1).DEFINE_WORK_YEAR
   mReport(0).REAL_LIFE = mReport(1).REAL_LIFE
   mReport(0).FLAG_CAN_OPERATE_NAME = mReport(1).FLAG_CAN_OPERATE_NAME
   mReport(0).ESTIMATE_VALUE = mReport(1).ESTIMATE_VALUE
   mReport(0).PER_VALUE = mReport(1).PER_VALUE
   mReport(0).EXCEED = mReport(1).EXCEED
   mReport(0).PLAN_YEAR = mReport(1).PLAN_YEAR
   mReport(0).LAST_REPAIR = mReport(1).LAST_REPAIR
   mReport(0).EQ_TYPE_NAME = mReport(1).EQ_TYPE_NAME
   mReport(0).EQ_CAP_NAME = mReport(1).EQ_CAP_NAME
   mReport(0).FLAG_CAN_OPERATE = mReport(1).FLAG_CAN_OPERATE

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
   mReport(1).EQUIP_VALUE = pData(CONST_EQUIP_VALUE)
   mReport(1).VALUE_CURRENT = pData(CONST_VALUE_CURRENT)
   mReport(1).PER_REPAIR = pData(CONST_PER_REPAIR)
   mReport(1).EQ_IND_ID = pData(CONST_EQ_IND_ID)
   mReport(1).DEFINE_WORK_YEAR = pData(CONST_DEFINE_WORK_YEAR)
   mReport(1).REAL_LIFE = pData(CONST_REAL_LIFE)
   mReport(1).FLAG_CAN_OPERATE_NAME = pData(CONST_FLAG_CAN_OPERATE_NAME)
   mReport(1).ESTIMATE_VALUE = pData(CONST_ESTIMATE_VALUE)
   mReport(1).PER_VALUE = pData(CONST_PER_VALUE)
   mReport(1).EXCEED = pData(CONST_EXCEED)
   mReport(1).PLAN_YEAR = pData(CONST_PLAN_YEAR)
   mReport(1).LAST_REPAIR = pData(CONST_LAST_REPAIR)
   mReport(1).EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
   mReport(1).EQ_CAP_NAME = pData(CONST_EQ_CAP_NAME)
   mReport(1).FLAG_CAN_OPERATE = pData(CONST_FLAG_CAN_OPERATE)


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
Dim sCaption1 As String, sCaption2 As String
Dim sCaption3 As String, sCaption4 As String
Dim sHeader As String

If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ในเงินทุน
   sCaption1 = gBudgetEquipType.NonGov_Desc & "ค่าเครื่องจักรกลของกรมทางหลวง"
Else
   sCaption1 = gBudgetEquipType.Gov_Desc & "ค่าเครื่องจักรกลของกรมทางหลวง"
End If
sCaption2 = "หน้าที่ " & mVSP.CurrentPage

sCaption3 = "บัญชีเครื่องจักรกลที่หน่วยงานขอจำหน่าย ประจำปีงบประมาณ " & mPara("BUDGET_YEAR")
sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")

With mVSP
      
     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder
     
     .FontName = G_FONTNAMETOP
     .FontSize = G_FONTSIZETOP  ' 16
     .TableBorder = tbNone
     '=================  New Line ==================
     .FontBold = True
     .TextAlign = taCenterTop
     .Text = sCaption1
     .FontSize = G_FONTSIZEHEADER  '14
     .FontBold = False
     .TextAlign = taRightTop
     .Text = sCaption2 & vbCrLf
     '=================  New Line ==================
     .FontSize = G_FONTSIZETOP  ' 16
     .FontBold = True
     .TextAlign = taCenterTop
     .Text = sCaption3
     .FontSize = G_FONTSIZEHEADER  '14
     .FontBold = False
     .TextAlign = taRightTop
     .Text = sCaption4 & vbCrLf
      
      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "||" & VSP_NEW_LINE, mCol, , , , , , True)
      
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

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   
   .TableBorder = tbNone
   .FontSize = G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   .TableBorder = tbNone
   If Trim$(mPara("ORG_CODE_FROM")) <> "" And Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "" Then
   
      sCaption1 = "เงื่อนไข : หน่วยงาน จาก : " & Trim$(mPara("ORG_CODE_FROM")) & " : " & Trim$(mPara("ORG_NAME_FROM"))
      sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("ORG_CODE_TO")) & " : " & Trim$(mPara("ORG_NAME_TO"))

      sCaption2 = "             รหัสประเภทเครื่องจักรกล จาก : " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & " : " & Trim$(mPara("EQ_TYPE_NAME_FROM"))
      sCaption2 = sCaption2 & " ถึง " & Trim$(mPara("EQ_TYPE_CODE_TO")) & " : " & Trim$(mPara("EQ_TYPE_NAME_TO"))
   
   ElseIf Trim$(mPara("ORG_CODE_FROM")) <> "" Then
      sCaption1 = "เงื่อนไข : หน่วยงาน จาก : " & Trim$(mPara("ORG_CODE_FROM")) & " : " & Trim$(mPara("ORG_NAME_FROM"))
      sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("ORG_CODE_TO")) & " : " & Trim$(mPara("ORG_NAME_TO"))
   Else
      sCaption1 = "เงื่อนไข : รหัสประเภทเครื่องจักรกล จาก : " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & " : " & Trim$(mPara("EQ_TYPE_NAME_FROM"))
      sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("EQ_TYPE_CODE_TO")) & " : " & Trim$(mPara("EQ_TYPE_NAME_TO"))
   End If
   
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      sCaption3 = "แบ่งตาม : หน่วยงาน"
   Else
      sCaption3 = "แบ่งตาม : รหัสประเภทเครื่องจักรกล"
   End If
   
   Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption1 & "||" & VSP_NEW_LINE, mCol, , , , , , True)
   If Trim$(sCaption2) <> "" Then
      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption2 & "||" & VSP_NEW_LINE, mCol, , , , , , True)
   End If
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

'Private Sub PrintHeaderTable()
'On Error GoTo ErrHandle
'Dim blnFBold As Boolean
'Dim lngFSize As Long
'Dim tblBorder As TableBorderSettings
'Dim sCaption As String
'Dim sHeader As String
'Dim lngstartY As Double
'Dim lngLineSpacing As Long
'Dim aSplit As Variant
'Dim i As Long
'
'With mVSP
'
'
'    lngFSize = .FontSize
'    blnFBold = .FontBold
'    tblBorder = .TableBorder
'
'   .FontName = G_FONTNAMEHEADER
'   .FontSize = 12 'G_FONTSIZEHEADER
'   .FontBold = G_FONTBOLDHEADER
'    lngstartY = .currentY
'
'
'
'   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.PageWidth - mVSP.MarginRight, lngstartY
'
'
'   '=======================================================
'   .FontSize = 10
'
'   .StartTable
'
'   Dim sCaption2 As String
'   Dim sCaption3 As String
'   Dim sCaption4 As String
'   Dim sCaption5 As String
'
'
'   sCaption = "ลำดับ|หมายเลข|"
'   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
'      sCaption = sCaption & "รหัสประเภท|"
'   Else
'      sCaption = sCaption & "หน่วยงาน|"
'   End If
'
'   sCaption2 = "ที่|เครื่องจักรกล|"
'   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
'      sCaption2 = sCaption2 & "เครื่องจักรกล|"
'   Else
'      sCaption2 = sCaption2 & "|"
'   End If
'
'   sCaption3 = "|||"
'   sCaption4 = "|||"
'   sCaption5 = "|||"
'
'
'   sCaption = sCaption & "ยี่ห้อ/รุ่น |หมายเลข|หมายเลข|เลขมิเตอร์|ราคาซื้อ|ราคาปัจจุบัน|ราคาปัจจุบัน|ค่าซ่อม|ดัชนี|อายุ|ใช้งาน|ใช้งาน |ประเมิน|ประเมินมูลค่า|จำนวนเท่า|แผนจัด|ซ่อมใหญ่|ผลการ;"
'   sCaption2 = sCaption2 & "(MODEL)   |คัชซีส์|เครื่องยนต์|สะสม|หรือได้มา|ตามมาตรฐาน|ตามดัชนีราคา|เป็น % ของดัชนี|สภาพ|มาตรฐาน|มาแล้ว|ได้/ไม่ได้|มูลค่า|เป็น % ของราคา||หาเครื่อง|ครั้ง|พิจารณา;"
'   sCaption3 = sCaption3 & "|||||สำนักงบฯ(บาท)|ผู้บริโภค|ราคาผู้บริโภค|ตาม|(ปี)|(ปี)||ตามสภาพ|ปัจจุบันตาม||จักรกล|สุดท้าย|;"
'   sCaption4 = sCaption4 & "|||||             |||จน.2||||เป็นจริง|ดัชนีราคา||ทดแทน|(ปี)|;"
'   sCaption5 = sCaption5 & "|||||             |||||||(บาท)|ผู้บริโภค||(ปี)||;"
'
'
'   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol, , , , , False, True)
'   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption2, mCol, , , , , False, True)
'   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption3, mCol, , , , , False, True)
'   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption4, mCol, , , , , False, True)
'   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption5, mCol, , , , , False, True)
'
'
'
'   Call .TableCell(8, tcFontSize, 1, 13)
'   Call .TableCell(8, tcFontSize, 2, 13)
'   Call .TableCell(8, tcFontSize, 3, 13)
'   Call .TableCell(8, tcFontSize, 4, 13)
'   Call .TableCell(8, tcFontSize, 5, 13)
'
'   Call .TableCell(8, tcFontSize, 1, 16)
'   Call .TableCell(8, tcFontSize, 2, 16)
'   Call .TableCell(8, tcFontSize, 3, 16)
'   Call .TableCell(8, tcFontSize, 4, 16)
'   Call .TableCell(8, tcFontSize, 5, 16)
'
'   Call .TableCell(8, tcFontSize, 1, 17)
'   Call .TableCell(8, tcFontSize, 2, 17)
'   Call .TableCell(8, tcFontSize, 3, 17)
'   Call .TableCell(8, tcFontSize, 4, 17)
'   Call .TableCell(8, tcFontSize, 5, 17)
'
'   Call .TableCell(8, tcFontSize, 1, 19)
'   Call .TableCell(8, tcFontSize, 2, 19)
'   Call .TableCell(8, tcFontSize, 3, 19)
'   Call .TableCell(8, tcFontSize, 4, 19)
'   Call .TableCell(8, tcFontSize, 5, 19)
'
'   Call .TableCell(8, tcFontSize, 1, 20)
'   Call .TableCell(8, tcFontSize, 2, 20)
'   Call .TableCell(8, tcFontSize, 3, 20)
'   Call .TableCell(8, tcFontSize, 4, 20)
'   Call .TableCell(8, tcFontSize, 5, 20)
'
'   Call .TableCell(8, tcFontSize, 1, 21)
'   Call .TableCell(8, tcFontSize, 2, 21)
'   Call .TableCell(8, tcFontSize, 3, 21)
'   Call .TableCell(8, tcFontSize, 4, 21)
'   Call .TableCell(8, tcFontSize, 5, 21)
'
'
'   .EndTable
'
'   '=======================================================
'
'
'
'
'
'
'
''    '########################  Line 1 ##################################
''   sCaption = "ลำดับ|หมายเลข|"
''   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
''      sCaption = sCaption & "รหัสประเภท|"
''   Else
''
''      sCaption = sCaption & "หน่วยงาน|"
''   End If
''   sCaption = sCaption & "ยี่ห้อ/รุ่น|หมายเลข|หมายเลข|เลขมิเตอร์|ราคาซื้อ|"
''   sCaption = sCaption & "ราคาปัจจุบัน|ราคาปัจจุบัน|ค่าซ่อม|"
''   sCaption = sCaption & "ดัชนีสภาพ|อายุมาตรฐาน|ใช้งานมาแล้ว|ใช้งาน |"
''   sCaption = sCaption & "ประเมินมูลค่า|ประเมินมูลค่า|"
''   sCaption = sCaption & "จำนวนเท่า|แผนการจัดหา|ซ่อมใหญ่|ผลการ;"
''
''   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)
''
''   '########################  Line 2 ##################################
''   sCaption = "ที่|เครื่องจักรกล|"
''   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
''      sCaption = sCaption & "เครื่องจักรกล|"
''   Else
''
''      sCaption = sCaption & "|"
''   End If
''   sCaption = sCaption & "(MODEL)|คัชซีส์|เครื่องยนต์|สะสม|หรือได้มา|"
''   sCaption = sCaption & "ตามมาตรฐาน|ตามดัชนีราคา|เป็น % ของดัชนี|"
''   sCaption = sCaption & "ตาม จน.2|(ปี)|(ปี)|ได้/ไม่ได้|"
''   sCaption = sCaption & "ตามสภาพ|เป็น % ของราคาปัจจุบัน|"
''   sCaption = sCaption & "จำนวนเท่า|เครื่องจักรกล|ครั้งสุดท้าย|พิจารณา;"
''
''   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)
''
''  '########################  Line 3 ##################################
''   sCaption = "||"
''   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
''      sCaption = sCaption & "|"
''   Else
''      sCaption = sCaption & "|"
''   End If
''   sCaption = sCaption & "|||||"
''   sCaption = sCaption & "สำนักงบฯ(บาท)|ผู้บริโภค|ราคาผู้บริโภค|"
''   sCaption = sCaption & "||||"
''   sCaption = sCaption & "เป็นจริง(บาท)|ตามดัชนีราคาผู้บริโภค|"
''   sCaption = sCaption & "|ทดแทน(ปี)|(ปี)|;"
''
''   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)
'
'   aSplit = Split(CONST_FORMAT_HEADER_TABLE, "|")
'   For i = 0 To UBound(aSplit) + 1
'      Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_HEADER_TABLE, i + 1, lngstartY, .currentY)
'   Next
'   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'
'   .FontSize = lngFSize
'   .FontBold = blnFBold
'   .TableBorder = tblBorder
'
'End With
'
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
'   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
'End Sub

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
End If
'Call PrintFooter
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
      
      yy = mVSP.currentY
      XX = mVSP.currentX
      .currentX = mVSP.MarginLeft
      .currentY = mVSP.PageHeight - (mVSP.MarginBottom + lngTextHeight)
      .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      .TextAlign = taLeftMiddle
      .Text = "รหัสรายงาน : " & SCREEN_ID
      .TextAlign = taCenterMiddle
      .Text = "กรมทางหลวง"
      .TextAlign = taRightMiddle
      .Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
      .currentX = XX
      .currentY = yy
      
      .FontSize = lngFSize
      .FontBold = blnFBold
      .TableBorder = tblBorder
      
   End With
   
   
End Sub

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption As String
Dim sHeader As String
Dim lngstartY As Double
Dim lngLineSpacing As Long
Dim aSplit As Variant
Dim i As Long

With mVSP
   
   
    lngFSize = .FontSize
    blnFBold = .FontBold
    tblBorder = .TableBorder
    
   .FontName = G_FONTNAMEHEADER
   .FontSize = 10 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
    lngstartY = .currentY
   
    
  
   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.PageWidth - mVSP.MarginRight, lngstartY
   

   '=======================================================
   .FontSize = 10

   .StartTable

   Dim sCaption2 As String
   Dim sCaption3 As String
   Dim sCaption4 As String
   Dim sCaption5 As String

    
   sCaption = "ลำ|หมายเลข|"
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      sCaption = sCaption & "ประเภท|"
   Else
      sCaption = sCaption & "หน่วยงาน|"
   End If
   
   sCaption2 = "ดับ|เครื่องจักรกล|"
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      sCaption2 = sCaption2 & "เครื่องจักรกล|"
   Else
      sCaption2 = sCaption2 & "|"
   End If
   
   sCaption3 = "ที่|||"
   sCaption4 = "|||"
   sCaption5 = "|||"
      
   
   sCaption = sCaption & "ยี่ห้อ/รุ่น |หมายเลข|หมายเลข|ประเมิน|ราคาซื้อ|ราคาปัจจุบัน|ราคาปัจจุบัน|ค่าซ่อม|ดัชนี|อายุ|ใช้งาน|ใช้งาน|ประเมิน|ประเมินมูลค่า|อายุ|ผล" & VSP_NEW_LINE
   sCaption2 = sCaption2 & "(MODEL)|คัชซีส์|เครื่องยนต์|ค่าซ่อม|หรือได้มา|ตามมาตร|ตามดัชนี|เป็น %|สภาพ|มาตร|มา|ได้|มูลค่า|เป็น % ของราคา|ใช้งาน|การ" & VSP_NEW_LINE
   sCaption3 = sCaption3 & "|||||ฐานสำนัก|ราคาผู้|ของดัชนี|ตาม|ฐาน |แล้ว|/|ตามสภาพ|ปัจจุบันตาม|ต่ออายุ|พิจารณา" & VSP_NEW_LINE
   sCaption4 = sCaption4 & "|||||งบฯ(บาท)|บริโภค |ราคาผู้|จน.2|(ปี)|(ปี)|ไม่ได้|เป็นจริง|ดัชนีราคา|มาตร|" & VSP_NEW_LINE
   sCaption5 = sCaption5 & "|||||||บริโภค|||||(บาท)|ผู้บริโภค|ฐาน|" & VSP_NEW_LINE
  
   
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol, , , , , False, True)
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption2, mCol, , , , , False, True)
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption3, mCol, , , , , False, True)
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption4, mCol, , , , , False, True)
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption5, mCol, , , , , False, True)

   
   
   Call .TableCell(8, tcFontSize, 1, 13)
   Call .TableCell(8, tcFontSize, 2, 13)
   Call .TableCell(8, tcFontSize, 3, 13)
   Call .TableCell(8, tcFontSize, 4, 13)
   Call .TableCell(8, tcFontSize, 5, 13)
   
   Call .TableCell(8, tcFontSize, 1, 14)
   Call .TableCell(8, tcFontSize, 2, 14)
   Call .TableCell(8, tcFontSize, 3, 14)
   Call .TableCell(8, tcFontSize, 4, 14)
   Call .TableCell(8, tcFontSize, 5, 14)

   Call .TableCell(8, tcFontSize, 1, 15)
   Call .TableCell(8, tcFontSize, 2, 15)
   Call .TableCell(8, tcFontSize, 3, 15)
   Call .TableCell(8, tcFontSize, 4, 15)
   Call .TableCell(8, tcFontSize, 5, 15)

   
   Call .TableCell(8, tcFontSize, 1, 16)
   Call .TableCell(8, tcFontSize, 2, 16)
   Call .TableCell(8, tcFontSize, 3, 16)
   Call .TableCell(8, tcFontSize, 4, 16)
   Call .TableCell(8, tcFontSize, 5, 16)
   
   Call .TableCell(8, tcFontSize, 1, 17)
   Call .TableCell(8, tcFontSize, 2, 17)
   Call .TableCell(8, tcFontSize, 3, 17)
   Call .TableCell(8, tcFontSize, 4, 17)
   Call .TableCell(8, tcFontSize, 5, 17)
   
   Call .TableCell(8, tcFontSize, 1, 18)
   Call .TableCell(8, tcFontSize, 2, 18)
   Call .TableCell(8, tcFontSize, 3, 18)
   Call .TableCell(8, tcFontSize, 4, 18)
   Call .TableCell(8, tcFontSize, 5, 18)
   
   Call .TableCell(8, tcFontSize, 1, 19)
   Call .TableCell(8, tcFontSize, 2, 19)
   Call .TableCell(8, tcFontSize, 3, 19)
   Call .TableCell(8, tcFontSize, 4, 19)
   Call .TableCell(8, tcFontSize, 5, 19)
   
   .EndTable
   
   '=======================================================
   
   
   
   
   
   
   
'    '########################  Line 1 ##################################
'   sCaption = "ลำดับ|หมายเลข|"
'   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
'      sCaption = sCaption & "รหัสประเภท|"
'   Else
'
'      sCaption = sCaption & "หน่วยงาน|"
'   End If
'   sCaption = sCaption & "ยี่ห้อ/รุ่น|หมายเลข|หมายเลข|เลขมิเตอร์|ราคาซื้อ|"
'   sCaption = sCaption & "ราคาปัจจุบัน|ราคาปัจจุบัน|ค่าซ่อม|"
'   sCaption = sCaption & "ดัชนีสภาพ|อายุมาตรฐาน|ใช้งานมาแล้ว|ใช้งาน |"
'   sCaption = sCaption & "ประเมินมูลค่า|ประเมินมูลค่า|"
'   sCaption = sCaption & "จำนวนเท่า|แผนการจัดหา|ซ่อมใหญ่|ผลการ;"
'
'   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)
'
'   '########################  Line 2 ##################################
'   sCaption = "ที่|เครื่องจักรกล|"
'   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
'      sCaption = sCaption & "เครื่องจักรกล|"
'   Else
'
'      sCaption = sCaption & "|"
'   End If
'   sCaption = sCaption & "(MODEL)|คัชซีส์|เครื่องยนต์|สะสม|หรือได้มา|"
'   sCaption = sCaption & "ตามมาตรฐาน|ตามดัชนีราคา|เป็น % ของดัชนี|"
'   sCaption = sCaption & "ตาม จน.2|(ปี)|(ปี)|ได้/ไม่ได้|"
'   sCaption = sCaption & "ตามสภาพ|เป็น % ของราคาปัจจุบัน|"
'   sCaption = sCaption & "จำนวนเท่า|เครื่องจักรกล|ครั้งสุดท้าย|พิจารณา;"
'
'   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)
'
'  '########################  Line 3 ##################################
'   sCaption = "||"
'   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
'      sCaption = sCaption & "|"
'   Else
'      sCaption = sCaption & "|"
'   End If
'   sCaption = sCaption & "|||||"
'   sCaption = sCaption & "สำนักงบฯ(บาท)|ผู้บริโภค|ราคาผู้บริโภค|"
'   sCaption = sCaption & "||||"
'   sCaption = sCaption & "เป็นจริง(บาท)|ตามดัชนีราคาผู้บริโภค|"
'   sCaption = sCaption & "|ทดแทน(ปี)|(ปี)|;"
'
'   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)
   
   aSplit = Split(CONST_FORMAT_HEADER_TABLE, "|")
   For i = 0 To UBound(aSplit) + 1
      Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_HEADER_TABLE, i + 1, lngstartY, .currentY)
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

'Private Sub PrintHeaderTable()
'On Error GoTo ErrHandle
'Dim blnFBold As Boolean
'Dim lngFSize As Long
'Dim tblBorder As TableBorderSettings
'Dim sCaption As String
'Dim sHeader As String
'Dim lngstartY As Double
'Dim lngLineSpacing As Long
'Dim aSplit As Variant
'Dim i As Long
'
'With mVSP
'
'
'    lngFSize = .FontSize
'    blnFBold = .FontBold
'    tblBorder = .TableBorder
'
'   .FontName = G_FONTNAMEHEADER
'   .FontSize = 10 'G_FONTSIZEHEADER
'   .FontBold = G_FONTBOLDHEADER
'    lngstartY = .currentY
'
'
'
'   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.PageWidth - mVSP.MarginRight, lngstartY
'
'   '########################  Line 1 ##################################
'   sCaption = "ลำดับ|หมายเลข|"
'   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
'      sCaption = sCaption & "รหัสประเภท|"
'   Else
'
'      sCaption = sCaption & "หน่วยงาน|"
'   End If
'   sCaption = sCaption & "ยี่ห้อ/รุ่น|หมายเลข|หมายเลข|เลขมิเตอร์|ราคาซื้อ|"
'   sCaption = sCaption & "ราคาปัจจุบัน|ราคาปัจจุบัน|ค่าซ่อม|"
'   sCaption = sCaption & "ดัชนีสภาพ|อายุมาตรฐาน|ใช้งานมาแล้ว|ใช้งาน |"
'   sCaption = sCaption & "ประเมินมูลค่า|ประเมินมูลค่า|"
'   sCaption = sCaption & "จำนวนเท่า|แผนการจัดหา|ซ่อมใหญ่|ผลการ;"
'
'   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)
'
'   '########################  Line 2 ##################################
'   sCaption = "ที่|เครื่องจักรกล|"
'   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
'      sCaption = sCaption & "เครื่องจักรกล|"
'   Else
'
'      sCaption = sCaption & "|"
'   End If
'   sCaption = sCaption & "(MODEL)|คัชซีส์|เครื่องยนต์|สะสม|หรือได้มา|"
'   sCaption = sCaption & "ตามมาตรฐาน|ตามดัชนีราคา|เป็น % ของดัชนี|"
'   sCaption = sCaption & "ตาม จน.2|(ปี)|(ปี)|ได้/ไม่ได้|"
'   sCaption = sCaption & "ตามสภาพ|เป็น % ของราคาปัจจุบัน|"
'   sCaption = sCaption & "จำนวนเท่า|เครื่องจักรกล|ครั้งสุดท้าย|พิจการณา;"
'
'   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)
'
'  '########################  Line 3 ##################################
'   sCaption = "||"
'   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
'      sCaption = sCaption & "|"
'   Else
'      sCaption = sCaption & "|"
'   End If
'   sCaption = sCaption & "|||||"
'   sCaption = sCaption & "สำนักงบฯ(บาท)|ผู้บริโภค|ราคาผู้บริโภค|"
'   sCaption = sCaption & "||||"
'   sCaption = sCaption & "เป็นจริง(บาท)|ตามดัชนีราคาผู้บริโภค|"
'   sCaption = sCaption & "|ทดแทน(ปี)|(ปี)|;"
'
'   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)
'
'   aSplit = Split(CONST_FORMAT_HEADER_TABLE, "|")
'   For i = 0 To UBound(aSplit) + 1
'      Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_HEADER_TABLE, i + 1, lngstartY, .currentY)
'   Next
'   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'
'   .FontSize = lngFSize
'   .FontBold = blnFBold
'   .TableBorder = tblBorder
'
'End With
'
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
'   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
'End Sub

'Private Sub PrintHeaderTable()
'Dim blnFBold As Boolean
'Dim lngFSize As Long
'Dim tblBorder As TableBorderSettings
'Dim sCaption As String
'   sCaption = "ลำดับ  ที่|หมายเลข เครื่องจักรกล|หน่วยงาน|ยี่ห้อ/รุ่น(MODEL)|หมายเลข คัชซีส์|หมายเลข เครื่องยนต์ (ENG. NO.)|ประเมินค่าซ่อม|"
'   sCaption = sCaption & "ราคาซื้อ หรือได้มา (บาท)|ราคา   ปัจจุบันตามมาตราฐาน  สำนักงบฯ (บาท)|ราคา   ปัจจุบันตามดัชนีราคาผู้บริโภค|"
'   sCaption = sCaption & "ค่าซ่อมเป็น%ของดัชนี ราคาผู้  บริโภค|ดัชนี สภาพตาม จน.|อายุ มาตรฐาน (ปี)|ใช้ งาน มา แล้ว (ปี)|"
'   sCaption = sCaption & "ใช้  งาน ได้/ ไม่ได้|ประเมินมูลค่า ตาม สภาพ เป็นจริง (บาท)|ประเมิน  มูลค่าเป็น % ของราคา  ปัจจุบันตามดัชนีราคา ผู้บริโภค|"
'   sCaption = sCaption & "จำนวน เท่า|แผนการจัดหา เครื่อง จักรทด แทน (ปี)|ซ่อม ใหญ่ครั้ง สุด ท้าย (ปี)|ผล การ พิจารณา"
'   With mVSP
''*******************เก็บค่า*************************
'   blnFBold = .FontBold
'   lngFSize = .FontSize
'   tblBorder = .TableBorder
''***************************************************
'   .FontSize = 8
'   .FontBold = False
'   .TableBorder = tbAll
'   .StartTable
'      Call .AddTable(CONST_FORMAT_HEADER_TABLE, "", sCaption, mCol, , , , , False, True)
'      Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 1, 21)
'   .EndTable
''*******************คืนค่า**************************
'   .FontBold = blnFBold
'   .FontSize = lngFSize
'   .TableBorder = tblBorder
''***************************************************
'   End With
'
'End Sub
