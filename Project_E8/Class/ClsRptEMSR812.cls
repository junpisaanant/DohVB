VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR812"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR812"
Private Const SCREEN_ID As String = "EMSR812"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private sAPPROVE_DATE As String
Private mOverleyY As Double
Private mTimeNo As String
Private mApproveDate As String

Private Const CONST_FORMAT_HEADER_REPORT = "<20|^60|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADERCON_REPORT = "<99|^1" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<99|1" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE = "^6|^8|^12|^27|^8|^7|^10|^11|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = "^6|^8|^12|<27|^8|^7|>10|>11|^10" & VSP_NEW_LINE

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
   'EQUIP_VALUE As String    'ราคาปัจจุบันตามสำนักงบฯ
   'EQ_IND_ID As String    'ดัชนีสภาตามจน.
   'SUM_AMOUNT As String
   'FLAG_CAN_OPERATE_NAME As String    'ใช้งานได้/ไม่ได้
   DEFINE_WORK_YEAR As String    'อายุมาตรฐาน(ปี)
   REAL_LIFE As String    'ใช้งานมาแล้ว(ปี)
   ESTIMATE_VALUE As String    'ประเมินมูลค่าตามสภาพเป็นจริง(บาท)
   'EXPENSE_LAST_YEAR As String
  ' RENT_LAST_YEAR As String
   'UTL_LAST_YEAR As String
   'REASON_DISPOSAL_NAME As String
   'FLAG_CAN_OPERATE As String    ' Flag ใช้งานได้/ไม่ได้
   LICENSE_NUM As String
End Type

Private mReport() As TypeMachine
Private Const CONST_COL_COUNT = 16
Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_EQ_NAME = 2
Private Const CONST_ORG_CODE_SCODE = 3
Private Const CONST_EQ_MAKE_MODEL_NAME = 4
Private Const CONST_CHASSIS_NUM = 5
Private Const CONST_ENGINE_NUM = 6
Private Const CONST_PURCHASE_AMOUNT = 7
Private Const CONST_DEFINE_WORK_YEAR = 8
Private Const CONST_REAL_LIFE = 9
Private Const CONST_ESTIMATE_VALUE = 10
Private Const CONST_EQ_TYPE_NAME = 11
Private Const CONST_EQ_CAP_NAME = 12
Private Const CONST_ORG_NAME = 13
Private Const CONST_LICENSE_NUM = 14
Private Const CONST_APPROVE_DATE = 15
'----------
Private lngTextHeight As Long
Private mDefineAge As String
Private Const CONST_MAX_ROW = 25
Private Const gMajorStatus = "Y"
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
   .Orientation = orPortrait
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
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

Dim in_TIMES_NO As String ', in_FLAG_APPROVE As String
Dim in_BUDGET_YEAR As String
Dim in_APPROVE_DATE As String, in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String, in_DISPOSAL_TYPE As String
Dim in_ORG_CODE_SCODE_FROM As String, in_ORG_CODE_SCODE_TO As String

Dim out_ORG_CODE_SCODE As String, out_DOH_NO As String
Dim out_EQ_TYPE_NAME As String, out_EQ_CAP_NAME As String
Dim out_EQ_MAKE_MODEL_NAME As String, out_CHASSIS_NUM As String
Dim out_ENGINE_NUM As String
Dim out_PURCHASE_AMOUNT As String
Dim out_LICENSE_NUM As String
Dim out_DEFINE_WORK_YEAR As String
Dim out_REAL_LIFE As String
Dim out_ESTIMATE_VALUE As String
Dim out_ORG_NAME As String
Dim out_APPROVE_DATE As String
Dim out_TIMES_NO As String

Dim strTimeNo As String

Dim lng_DOH_NO As Long, lng_EQ_NAME As Long, lng_ORG_CODE_SCODE As Long
Dim lng_EQ_MAKE_MODEL_NAME As Long, lng_CHASSIS_NUM As Long, lng_ENGINE_NUM As Long
Dim lng_PURCHASE_AMOUNT As Long, lng_ORG_NAME As Long
Dim lng_DEFINE_WORK_YEAR As Long, lng_REAL_LIFE As Long
Dim lng_ESTIMATE_VALUE As Long
Dim lng_EQ_TYPE_NAME As Long
Dim lng_EQ_CAP_NAME As Long, lng_LICENSE_NUM As Long
Dim lng_APPROVE_DATE As Long
Dim lng_TIMES_NO As Long
Dim mServiceName As String
Dim blnEOF As Boolean

preview_report = False
in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
in_TIMES_NO = Trim$(mPara("TIMES_NO"))
in_DISPOSAL_TYPE = Trim$(mPara("DISPOSAL_TYPE"))
If mPara("APPROVE_DATE") <> "__/__/____" Then
      in_APPROVE_DATE = DateDMY2YMD(Trim$(mPara("APPROVE_DATE")))
   sAPPROVE_DATE = DateDMY2YMD(Trim$(mPara("APPROVE_DATE")))
   in_APPROVE_DATE = sAPPROVE_DATE
End If

in_ORG_CODE_SCODE_FROM = Trim$(mPara("ORG_CODE_SCODE_FROM"))
in_ORG_CODE_SCODE_TO = Trim$(mPara("ORG_CODE_SCODE_TO"))
If Len(in_ORG_CODE_SCODE_FROM) > 0 Then
   in_ORG_CODE_SCODE_FROM = Format_OrgAddress(in_ORG_CODE_SCODE_FROM, False)
End If
If Len(in_ORG_CODE_SCODE_TO) > 0 Then
   in_ORG_CODE_SCODE_TO = Format_OrgAddress(in_ORG_CODE_SCODE_TO, False)
End If

in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))

If Not GetDefineAge Then GoTo BEFORE_EXIT

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "TIMES_NO", in_TIMES_NO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "FLAG_APPROVE", gMajorStatus) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If in_APPROVE_DATE <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "APPROVE_DATE", in_APPROVE_DATE) Then GoTo BEFORE_EXIT
End If
If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_FROM", in_ORG_CODE_SCODE_FROM) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_TO", in_ORG_CODE_SCODE_TO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_TYPE", in_DISPOSAL_TYPE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT

mServiceName = "E8_RepEMSR812"
Call SET_FormatPage
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   mCancelPrintHeaderReport = False
   mCancelPrintHeaderTable = False
   mTimeNo = in_TIMES_NO
   mApproveDate = ThaiShortDate(in_APPROVE_DATE)
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   GoTo END_PREVIEW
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
out_PURCHASE_AMOUNT = SASDGetValue(gSaSc, rcode, "PURCHASE_AMOUNT")
out_DEFINE_WORK_YEAR = SASDGetValue(gSaSc, rcode, "DEFINE_WORK_YEAR")
out_REAL_LIFE = SASDGetValue(gSaSc, rcode, "REAL_LIFE")

'out_ESTIMATE_VALUE = SASDGetValue(gSaSc, rcode, "ESTIMATE_VALUE")
'รายงาน 812  ใช้ PRESENT_VALUE
out_ESTIMATE_VALUE = SASDGetValue(gSaSc, rcode, "PRESENT_VALUE")

out_LICENSE_NUM = SASDGetValue(gSaSc, rcode, "LICENSE_NUM")
out_APPROVE_DATE = SASDGetValue(gSaSc, rcode, "APPROVE_DATE")
out_TIMES_NO = SASDGetValue(gSaSc, rcode, "TIMES_NO")

lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
ReDim pData(CONST_COL_COUNT - 1) As String
ReDim mReport(1) As TypeMachine

 lng_DOH_NO = 1: lng_EQ_NAME = 1: lng_ORG_CODE_SCODE = 1
 lng_EQ_MAKE_MODEL_NAME = 1: lng_CHASSIS_NUM = 1: lng_ENGINE_NUM = 1
 lng_PURCHASE_AMOUNT = 1: lng_LICENSE_NUM = 1
 lng_DEFINE_WORK_YEAR = 1: lng_REAL_LIFE = 1
 lng_ESTIMATE_VALUE = 1: lng_ORG_NAME = 1
 lng_EQ_TYPE_NAME = 1
 lng_EQ_CAP_NAME = 1: lng_APPROVE_DATE = 1
 lng_TIMES_NO = 1

'Call SET_FormatPage

pData(CONST_APPROVE_DATE) = GetParam(out_APPROVE_DATE, lng_APPROVE_DATE, blnEOF)
'sAPPROVE_DATE = ThaiDate(Trim$(pData(CONST_APPROVE_DATE)))
If mPara("APPROVE_DATE") <> gConstMskDate Then
   sAPPROVE_DATE = ThaiShortDate(DateDMY2YMD(Trim$(mPara("APPROVE_DATE"))))
Else
   sAPPROVE_DATE = ThaiShortDate(Trim$(pData(CONST_APPROVE_DATE)))
End If
lng_APPROVE_DATE = 1 'Reset value

mCancelPrintHeaderReport = True
mCancelPrintHeaderTable = True
mVSP.newlineSymbol = VSP_NEW_LINE
mVSP.TableSep = VSP_TABLE_SEP
mVSP.StartDoc
mVSP.FontName = G_FONTNAMEDETAIL
mVSP.FontSize = 12 'G_FONTSIZEDETAIL
mVSP.FontBold = G_FONTBOLDDETAIL

mTimeNo = ""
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
   pData(CONST_PURCHASE_AMOUNT) = Format_Number(GetParam(out_PURCHASE_AMOUNT, lng_PURCHASE_AMOUNT, blnEOF), 2, True)
   pData(CONST_LICENSE_NUM) = GetParam(out_LICENSE_NUM, lng_LICENSE_NUM, blnEOF)
   pData(CONST_DEFINE_WORK_YEAR) = GetParam(out_DEFINE_WORK_YEAR, lng_DEFINE_WORK_YEAR, blnEOF)
   pData(CONST_REAL_LIFE) = GetParam(out_REAL_LIFE, lng_REAL_LIFE, blnEOF)
   pData(CONST_ESTIMATE_VALUE) = Format_Number(GetParam(out_ESTIMATE_VALUE, lng_ESTIMATE_VALUE, blnEOF), 2, True)
   
   strTimeNo = GetParam(out_TIMES_NO, lng_TIMES_NO, blnEOF)
   mApproveDate = ThaiShortDate(GetParam(out_APPROVE_DATE, lng_APPROVE_DATE, blnEOF))
   
   If mTimeNo <> strTimeNo Then
      mTimeNo = strTimeNo
      If i = 1 Then
         mCancelPrintHeaderReport = False
         mCancelPrintHeaderTable = False
         mVSP_NewPage
      Else
         mVSP.NewPage
      End If
   End If

 '---------
 '---------
''   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
''      If Trim$(pData(CONST_ORG_CODE_SCODE)) <> Trim$(mReport(1).ORG_CODE_SCODE) Then
''         iNoCount = 0
''      End If
''   Else  ' ประเภท
      If Trim$(Mid$(pData(CONST_DOH_NO), 1, 2)) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
         iNoCount = 0
      End If
''   End If
   
   iNoCount = iNoCount + 1
   pData(CONST_NO) = iNoCount
  
   Call GetData(pData)
   Call PrintDetail(i)
Next

END_PREVIEW:
'Call PrintFooter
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

lngMaxRow = val(mVSP.CurrentPage) * val(CONST_MAX_ROW)

If Index > lngMaxRow Then   'check ว่า จำนวน record มากกว่าในแต่ละหน้าหรือยัง
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.NewPage
End If

'If Trim$(mPara("TYPE")) = "TYPE_ORG" Then  ' หน่วยงาน
'    sCaption = mReport(1).ORG_CODE_SCODE & " : " & mReport(1).Org_Name
'Else
   sCaption = mReport(1).EQ_TYPE_CODE & " : " & mReport(1).EQ_TYPE_NAME
'End If

If Index = 1 Then  '  แถวแรก
   mVSP.FontBold = True
   StartY = mVSP.currentY
   Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||" & VSP_NEW_LINE, mCol)
   'lngTextHeight = mVSP.currentY - StartY   ' เก็บความสูงของ text
   mVSP.FontBold = False
Else
''If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
      'If Trim$(mReport(0).ORG_CODE_SCODE) <> Trim$(mReport(1).ORG_CODE_SCODE) Then
'         mVSP.FontBold = True
'         Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||;", mCol)
'         mVSP.FontBold = False
'      End If
''   Else  ' ประเภท
''
      If Trim$(mReport(0).EQ_TYPE_CODE) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
         mVSP.FontBold = True
         Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||" & VSP_NEW_LINE, mCol)
         mVSP.FontBold = False
      End If
''   End If
End If

sDetail = mReport(1).No & "|"
'If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
'   sCaption = mReport(1).EQ_TYPE_CODE & " : " & mReport(1).EQ_TYPE_NAME
'Else
      ' Splerk Mod 04/มิย/2547 sCaption = mReport(1).ORG_CODE_SCODE & " : " & mReport(1).Org_Name
   sCaption = mReport(1).ORG_CODE_SCODE
'End If

sDetail = sDetail & sCaption & "|" & mReport(1).DOH_NO & "|" & mReport(1).EQ_MAKE_MODEL_NAME & "|"
sDetail = sDetail & mReport(1).DEFINE_WORK_YEAR & "|" & mReport(1).REAL_LIFE & "|"
sDetail = sDetail & Format_Number(mReport(1).PURCHASE_AMOUNT, 2, True) & "|"
sDetail = sDetail & Format_Number(mReport(1).ESTIMATE_VALUE, 2, True) & "|"
sDetail = sDetail & mReport(1).LICENSE_NUM & "|" & VSP_NEW_LINE

If lngTextHeight + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
   If mVSP.SaveFile Then
     If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If
'   Call PrintFooter
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
   mVSP.NewPage
End If

Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, sHeader, sDetail, mCol)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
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
If Not SASDAddVar(gSaSc, pSASD, "FLAG_APPROVE", gMajorStatus) Then GoTo BEFORE_EXIT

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
   mReport(0).PURCHASE_AMOUNT = mReport(1).PURCHASE_AMOUNT
   mReport(0).DEFINE_WORK_YEAR = mReport(1).DEFINE_WORK_YEAR
   mReport(0).REAL_LIFE = mReport(1).REAL_LIFE
   mReport(0).ESTIMATE_VALUE = mReport(1).ESTIMATE_VALUE
   mReport(0).EQ_TYPE_NAME = mReport(1).EQ_TYPE_NAME
   mReport(0).EQ_CAP_NAME = mReport(1).EQ_CAP_NAME
   mReport(0).LICENSE_NUM = mReport(1).LICENSE_NUM

   mReport(1).No = pData(CONST_NO)
   mReport(1).EQ_TYPE_CODE = Mid$(pData(CONST_DOH_NO), 1, 2)
   mReport(1).DOH_NO = pData(CONST_DOH_NO)
   mReport(1).EQ_NAME = pData(CONST_EQ_NAME)
   mReport(1).ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   mReport(1).Org_Name = pData(CONST_ORG_NAME)
   mReport(1).EQ_MAKE_MODEL_NAME = pData(CONST_EQ_MAKE_MODEL_NAME)
   mReport(1).CHASSIS_NUM = pData(CONST_CHASSIS_NUM)
   mReport(1).ENGINE_NUM = pData(CONST_ENGINE_NUM)
   mReport(1).PURCHASE_AMOUNT = pData(CONST_PURCHASE_AMOUNT)
   mReport(1).DEFINE_WORK_YEAR = pData(CONST_DEFINE_WORK_YEAR)
   mReport(1).REAL_LIFE = pData(CONST_REAL_LIFE)
   mReport(1).ESTIMATE_VALUE = pData(CONST_ESTIMATE_VALUE)
   mReport(1).EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
   mReport(1).EQ_CAP_NAME = pData(CONST_EQ_CAP_NAME)
   mReport(1).LICENSE_NUM = pData(CONST_LICENSE_NUM)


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
Dim sCaption5 As String
Dim sHeader As String
Dim sY As Long

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ในเงินทุน
      sCaption1 = gBudgetEquipType.NonGov_Desc & "ค่าเครื่องจักรกลของกรมทางหลวง"
   Else
      sCaption1 = gBudgetEquipType.Gov_Desc & "ค่าเครื่องจักรกลของกรมทางหลวง"
   End If
   sCaption2 = "หน้าที่ " & mVSP.CurrentPage
   sCaption3 = "รายละเอียดเครื่องจักรกลที่ได้รับอนุมัติจำหน่าย"
   sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
   sCaption5 = "|ครั้งที่ " & mTimeNo & "/" & mPara("BUDGET_YEAR") & " วันที่อนุมัติ " & mApproveDate & "|" & VSP_NEW_LINE
With mVSP

     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder
     
      mOverleyY = .currentY
      Call PrintHeaderGlobal(mVSP, sCaption1, sCaption3, GetServerUserDate(True), , , , "<28|^44|>28" & VSP_NEW_LINE)
      sY = .currentY
      
'     .FontName = G_FONTNAMETOP
'     .FontSize = G_FONTSIZETOP  ' 16
'     .TableBorder = tbNone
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
'     .Text = sCaption3 & vbCrLf
''     .FontSize = G_FONTSIZEHEADER  '14
''     .FontBold = False
''     .TextAlign = taRightTop
''     .Text = sCaption4 & vbCrLf
'      '=================  New Line ==================
'     .FontSize = G_FONTSIZETOP  ' 16
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption5
'     .FontSize = G_FONTSIZEHEADER  '14
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption4 & vbCrLf
'
   .FontName = G_FONTNAMETOP
   .TableBorder = tbNone
   .TextAlign = taCenterTop
   .currentX = .MarginLeft       'กำหนดจุดเริ่มต้นของ x
   .currentY = .MarginTop       'กำหนดจุดเริ่มต้นของ y
   .FontSize = 16
   .FontBold = True
   .currentY = sY - 300
   Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption5, mCol)
'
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
   sCaption2 = "เงื่อนไข"
   Call .AddTable(CONST_FORMAT_HEADERCON_REPORT, sHeader, sCaption2 & "|" & VSP_NEW_LINE, mCol)
   
   If Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "" Then
      sCaption2 = ": รหัสประเภทเครื่องจักรกล จาก " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & " : " & Trim$(mPara("EQ_TYPE_NAME_FROM"))
      sCaption2 = sCaption2 & " ถึง " & Trim$(mPara("EQ_TYPE_CODE_TO")) & " : " & Trim$(mPara("EQ_TYPE_NAME_TO"))
   End If
   Call .AddTable(CONST_FORMAT_HEADERCON_REPORT, sHeader, sCaption2 & "|" & VSP_NEW_LINE, mCol)

   If Len(Trim$(mPara("ORG_CODE_SCODE_FROM"))) > 0 Then
      sCaption2 = ": ศูนย์เครื่องจักรกล จาก " & Trim$(mPara("ORG_CODE_SCODE_FROM")) & " : " & Trim$(mPara("ORG_NAME_FROM"))
      sCaption2 = sCaption2 & " ถึง " & Trim$(mPara("ORG_CODE_SCODE_TO")) & " : " & Trim$(mPara("ORG_NAME_TO"))
      Call .AddTable(CONST_FORMAT_HEADERCON_REPORT, sHeader, sCaption2 & "|" & VSP_NEW_LINE, mCol)
   End If
   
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
Dim sCaption As String
Dim sHeader As String
Dim lngstartY As Long
Dim lngLineSpacing As Long

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   lngstartY = .currentY
   lngLineSpacing = .LineSpacing
   
   .FontName = G_FONTNAMEHEADER
   .FontSize = 12 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
       
   .TableBorder = tbColumns
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   '########################  Line 1 ##################################
     sCaption = "ลำดับ" & vbCrLf & "ที่|รหัส" & vbCrLf & "ศูนย์เครื่องจักรกล|หมายเลข" & vbCrLf & " เครื่องจักรกล|"
'   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
'      sCaption = sCaption & "ประเภท|"
'   Else
'      sCaption = sCaption & "ศูนย์เครื่องจักรกล|"
'   End If
   sCaption = sCaption & "ยี่ห้อ-รุ่น" & vbCrLf & "(MODEL)|"
   sCaption = sCaption & "อายุใช้งาน" & vbCrLf & "มาตรฐาน" & vbCrLf & "(ปี)|ใช้งาน" & vbCrLf & "มาแล้ว" & vbCrLf & "(ปี)|"
   sCaption = sCaption & "ราคาซื้อ" & vbCrLf & "(บาท)" & vbCrLf & "หรือได้มา|ประเมินค่า" & vbCrLf & "ตามสภาพ" & vbCrLf & "เป็นจริง(บาท)|"
   sCaption = sCaption & "หมายเลข" & vbCrLf & "ทะเบียน" & VSP_NEW_LINE
   
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)
'   sCaption = "ลำดับ|รหัส|หมายเลข|"
''   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
''      sCaption = sCaption & "ประเภท|"
''   Else
''      sCaption = sCaption & "ศูนย์เครื่องจักรกล|"
''   End If
'   sCaption = sCaption & "ยี่ห้อ-รุ่น|"
'   sCaption = sCaption & "อายุใช้งาน|ใช้งาน |"
'   sCaption = sCaption & "ราคาซื้อ|ประเมินค่า|"
'   sCaption = sCaption & "หมายเลข;"
'
'   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)
'
'   '########################  Line 2 ##################################
'   sCaption = "ที่|หน่วย|"
''   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
''      sCaption = sCaption & "เครื่องจักรกล|"
''   Else
''      sCaption = sCaption & "|"
''   End If
'   sCaption = sCaption & "เครื่องจักรกล|(MODEL)|"
'   sCaption = sCaption & "มาตรฐาน|มาแล้ว|หรือได้มา|ตามสภาพ|"
'   sCaption = sCaption & "ทะเบียน;"
'
'   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)
'
'  '########################  Line 3 ##################################
'   sCaption = "|งาน|"
''   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
''      sCaption = sCaption & "|"
''   Else
''      sCaption = sCaption & "|"
''   End If
'   sCaption = sCaption & "||"
'   sCaption = sCaption & "(ปี)|(ปี)|"
'   sCaption = sCaption & "(บาท)|เป็นจริง(บาท)|"
'   sCaption = sCaption & "|;"
'
'   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol, , , , , False)
'
'
   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.MarginLeft, mVSP.currentY
   .DrawLine mVSP.PageWidth - mVSP.MarginRight, lngstartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY

   .LineSpacing = lngLineSpacing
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

