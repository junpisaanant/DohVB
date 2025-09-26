VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR308"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR308"
Private Const SCREEN_ID As String = "EMSR308"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long

'*************************************
Private Total_Sum_Petrol As Long    '*
Private Total_Sum_Part As Long      '*
Private Total_Sum_Labour As Long    '*
Private Total_Sum_Private As Long   '*
Private Total_All As Long           '*
'*************************************

Private mBudgetEquipTypeDesc As String

Private Const SizeFontHead = 16
Private Const SizeFontHead2 = 14
Private Const SizeFontCondition = 14
Private Const SizeFontTable = 12
Private Const SizeFontDetail = 12
Private Const SizeFontFooter = 12
Private Const CONST_FORMAT_TABLE = "^12|^20|^25|^25|^20|^20|^25|^25|^25|^25|^15|^28" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "^12|^20|<25|<25|>20|>20|>25|>25|>25|>25|>15|<28" & VSP_NEW_LINE

Private Type EMSR308
   OWNER_ORG_ID As String
   OWNER_ORG_CODE_SCODE As String
   OWNER_ORG_NAME As String
   DOH_NO As String
   EQ_TYPE_CODE As String
   EQ_TYPE_NAME As String
   EQ_MAKE_CODE As String
   EQ_MAKE_NAME As String
   EQ_MODEL_CODE As String
   EQ_MODEL_NAME As String
   ROW_COUNT As String
   DOC_ID As String
   CLOSE_DATE As String
   FLAG_FOR_JOB As String
   DOC_NO As String
   METER_DEFINE As String
   METER_ACTUAL As String
   SUM_PETROL As String
   SUM_PART As String
   SUM_LABOUR As String
   SUM_PRIVATE As String
   SERVICE_CODE As String
   OPERATE_NAME As String
End Type

Private mReport As EMSR308

Private Const CONST_COL_COUNT = 23
Private Const CONST_OWNER_ORG_ID = 0               'Number (9)
Private Const CONST_OWNER_ORG_CODE_SCODE = 1       'Char(5)
Private Const CONST_OWNER_ORG_NAME = 2             'Char(5)
Private Const CONST_DOH_NO = 3                     'Char(9)
Private Const CONST_EQ_TYPE_CODE = 4               'รหัสประเภท  Char(2)
Private Const CONST_EQ_TYPE_NAME = 5               'ประเภท   Char(2)
Private Const CONST_EQ_MAKE_CODE = 6               'ยี่ห้อ   Char(250)
Private Const CONST_EQ_MAKE_NAME = 7               'ยี่ห้อ   Char(250)
Private Const CONST_EQ_MODEL_CODE = 8              'รุ่น  Char(250)
Private Const CONST_EQ_MODEL_NAME = 9              'รุ่น  Char(250)
Private Const CONST_ROW_COUNT = 10                 'จำนวน Record   Number (5)
Private Const CONST_DOC_ID = 11                    '[N]  ID ตารางบริการ/ใบขอซ่อม Number(9)
Private Const CONST_CLOSE_DATE = 12                '[N] วันที่ปิดงาน   Date
Private Const CONST_FLAG_FOR_JOB = 13              '[N]  รหัสประเภทการซ่อม Char(1)
Private Const CONST_DOC_NO = 14                    '[N]  เลขที่เอกสาร   VarChar2(20)
Private Const CONST_METER_DEFINE = 15              '[N]  มิเตอร์ที่กำหนด   Number(9)
Private Const CONST_METER_ACTUAL = 16              '[N]  มิเตอร์เริ่มซ่อม  Number(9)
Private Const CONST_SUM_PETROL = 17                '[N] ค่าน้ำมัน   Number(16,2)
Private Const CONST_SUM_PART = 18                  '[N]   ค่าอะไหล่   Number(16,2)
Private Const CONST_SUM_LABOUR = 19                '[N] ค่าแรง   Number(16,2)
Private Const CONST_SUM_PRIVATE = 20               '[N]   ค่าจ้าง  Number(16,2)
Private Const CONST_SERVICE_CODE = 21              '[N]  รหัสบริการ  Char(2)
Private Const CONST_OPERATE_NAME = 22              '[N]  หน่วยงานที่บริการ Varchar2 (250)

Private mblLastPage As Boolean

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mPara = New Collection
   
   mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   If Not mPara Is Nothing Then Set mPara = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle

   Call mPara.Add(Item, Key)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
   err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CGrdArray)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_CGridArray")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_CGridArray", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_clsReport_CGridArrayIndex")
   err.Raise gErrhandler.LastErrNo, "PropLet_clsReport_CGridArrayIndex", gErrhandler.LastErrMsg
End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
Dim i As Long
   For i = 1 To mPara.count
      mPara.Remove (i)
   Next
   Set mPara = Nothing
   Set mPara = New Collection
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
   err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   If mVSP Is Nothing Then GoTo BEFORE_EXIT
   clsReport_Previews = Preview_Report(errcode)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle

   Set mVSP = RHS

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property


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
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If


   Call PrintHeaderReport
   Call PrintCondition(mReport.OWNER_ORG_CODE_SCODE, mReport.OWNER_ORG_NAME, mReport.DOH_NO, mReport.EQ_TYPE_NAME, mReport.EQ_MAKE_NAME, mReport.EQ_MODEL_NAME)
   Call PrintHeaderTable
'   Call PrintFooter
   
   
   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Function Preview_Report(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData() As String
Dim ServiceName As String
Dim blnEOF As Boolean
Dim i As Long

Dim in_BUDGET_EQUIP_TYPE As String           'ประเภทเงิน'F' : ในเงินทุน'B' : นอกเงินทุน Char(1)
Dim in_DOH_ID   As String                    'รหัสอ้างอิงของหมายเลขรหัสกรม  Number(9)
Dim in_DOH_NO   As String                    'หมายเลขรหัสกรม CHAR(9)
Dim in_FLAG_FOR_JOB   As String              'L หล่อลื่น R ซ่อมบำรุง O ซ่อมปรับปรุงสภาพ A ทั้งหมด  Char(1)
Dim in_FLAG_FOR_TRANS As String              'Y แสดงประวัติเครื่องจักรก่อนการโอนเป็นงานเงินทุนด้วย N ไม่แสดงประวัติก่อนหน้า Char(1)
Dim in_date_from   As String                 ' จาก  Date
Dim in_date_to  As String                    'วันที่ปิดงานถึง   Date

Dim out_OWNER_ORG_ID      As String          'Number (9)
Dim out_owner_org_code_scode    As String    'Char(5)
Dim out_OWNER_ORG_NAME    As String          'Char(5)
Dim out_doh_no      As String                'Char(9)
Dim out_EQ_TYPE_CODE   As String             'รหัสประเภท  Char(2)
Dim out_EQ_TYPE_NAME   As String             'ประเภท   Char(2)
Dim out_EQ_MAKE_CODE   As String             'ยี่ห้อ   Char(250)
Dim out_EQ_MAKE_NAME   As String             'ยี่ห้อ   Char(250)
Dim out_EQ_MODEL_CODE  As String             'รุ่น  Char(250)
Dim out_EQ_MODEL_NAME  As String             'รุ่น  Char(250)

Dim out_row_count As String                  '  จำนวน Record   Number (5)
Dim out_DOC_ID As String                     '[N]  ID ตารางบริการ/ใบขอซ่อม Number(9)
Dim out_CLOSE_DATE As String                 '[N] วันที่ปิดงาน   Date
Dim out_FLAG_FOR_JOB As String               '[N]  รหัสประเภทการซ่อม Char(1)
Dim out_DOC_NO As String                     '[N]  เลขที่เอกสาร   VarChar2(20)
Dim out_METER_DEFINE As String               '[N]  มิเตอร์ที่กำหนด   Number(9)
Dim out_METER_ACTUAL As String               '[N]  มิเตอร์เริ่มซ่อม  Number(9)
Dim out_SUM_PETROL As String                 '[N] ค่าน้ำมัน   Number(16,2)
Dim out_SUM_PART As String                   '[N]   ค่าอะไหล่   Number(16,2)
Dim out_SUM_LABOUR As String                 '[N] ค่าแรง   Number(16,2)
Dim out_SUM_PRIVATE As String                '[N]   ค่าจ้าง  Number(16,2)
Dim out_SERVICE_CODE As String               '[N]  รหัสบริการ  Char(2)
Dim out_OPERATE_NAME As String               '[N]  หน่วยงานที่บริการ Varchar2 (250)

Dim lng_DOC_ID As Long
Dim lng_CLOSE_DATE As Long
Dim lng_FLAG_FOR_JOB As Long
Dim lng_DOC_NO As Long
Dim lng_METER_DEFINE As Long
Dim lng_METER_ACTUAL As Long
Dim lng_SUM_PETROL As Long
Dim lng_SUM_PART As Long
Dim lng_SUM_LABOUR As Long
Dim lng_SUM_PRIVATE As Long
Dim lng_SERVICE_CODE As Long
Dim lng_OPERATE_NAME As Long

   lng_DOC_ID = 1
   lng_CLOSE_DATE = 1
   lng_FLAG_FOR_JOB = 1
   lng_DOC_NO = 1
   lng_METER_DEFINE = 1
   lng_METER_ACTUAL = 1
   lng_SUM_PETROL = 1
   lng_SUM_PART = 1
   lng_SUM_LABOUR = 1
   lng_SUM_PRIVATE = 1
   lng_SERVICE_CODE = 1
   lng_OPERATE_NAME = 1

   Preview_Report = False

   in_BUDGET_EQUIP_TYPE = Trim$(mPara("BUDGET_EQUIP_TYPE"))
   in_DOH_ID = Trim$(mPara("DOH_ID"))
   in_DOH_NO = Trim$(mPara("DOH_NO"))
   in_FLAG_FOR_JOB = Trim$(mPara("FLAG_FOR_JOB"))
   in_FLAG_FOR_TRANS = Trim$(mPara("FLAG_FOR_TRANS"))
   in_date_from = DateDMY2YMD(Trim$(mPara("DATE_FROM")))
   in_date_to = DateDMY2YMD(Trim$(mPara("DATE_TO")))

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_JOB", in_FLAG_FOR_JOB) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_TRANS", in_FLAG_FOR_TRANS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DATE_FROM", in_date_from) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DATE_TO", in_date_to) Then GoTo BEFORE_EXIT
   If in_DOH_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_ID", in_DOH_ID) Then GoTo BEFORE_EXIT
   End If
   If in_DOH_NO <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", Format_Machine(in_DOH_NO, False)) Then GoTo BEFORE_EXIT
   End If

   ServiceName = "E3_SrhRepairHistory"
   If Not CallService(gSASc, ServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   out_OWNER_ORG_ID = SASDGetValue(gSASc, rcode, "OWNER_ORG_ID")
   out_owner_org_code_scode = SASDGetValue(gSASc, rcode, "OWNER_ORG_CODE_SCODE")
   out_OWNER_ORG_NAME = SASDGetValue(gSASc, rcode, "OWNER_ORG_NAME")
   out_doh_no = SASDGetValue(gSASc, rcode, "DOH_NO")
   out_EQ_TYPE_CODE = SASDGetValue(gSASc, rcode, "EQ_TYPE_CODE")
   out_EQ_TYPE_NAME = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
   out_EQ_MAKE_CODE = SASDGetValue(gSASc, rcode, "EQ_MAKE_CODE")
   out_EQ_MAKE_NAME = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
   out_EQ_MODEL_CODE = SASDGetValue(gSASc, rcode, "EQ_MODEL_CODE")
   out_EQ_MODEL_NAME = SASDGetValue(gSASc, rcode, "EQ_MODEL_NAME")

   out_row_count = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   out_DOC_ID = SASDGetValue(gSASc, rcode, "DOC_ID")
   out_CLOSE_DATE = SASDGetValue(gSASc, rcode, "CLOSE_DATE")
   out_FLAG_FOR_JOB = SASDGetValue(gSASc, rcode, "FLAG_FOR_JOB")
   out_DOC_NO = SASDGetValue(gSASc, rcode, "DOC_NO")
   out_METER_DEFINE = SASDGetValue(gSASc, rcode, "METER_DEFINE")
   out_METER_ACTUAL = SASDGetValue(gSASc, rcode, "METER_ACTUAL")
   out_SUM_PETROL = SASDGetValue(gSASc, rcode, "SUM_PETROL")
   out_SUM_PART = SASDGetValue(gSASc, rcode, "SUM_PART")
   out_SUM_LABOUR = SASDGetValue(gSASc, rcode, "SUM_LABOUR")
   out_SUM_PRIVATE = SASDGetValue(gSASc, rcode, "SUM_PRIVATE")
   out_SERVICE_CODE = SASDGetValue(gSASc, rcode, "SERVICE_CODE")
   out_OPERATE_NAME = SASDGetValue(gSASc, rcode, "OPERATE_NAME")

   mReport.OWNER_ORG_ID = out_OWNER_ORG_ID
   mReport.OWNER_ORG_CODE_SCODE = Format_OrgAddress(out_owner_org_code_scode)
   mReport.OWNER_ORG_NAME = out_OWNER_ORG_NAME
   mReport.DOH_NO = Format_Machine(out_doh_no)
   mReport.EQ_TYPE_CODE = out_EQ_TYPE_CODE
   mReport.EQ_TYPE_NAME = out_EQ_TYPE_NAME
   mReport.EQ_MAKE_CODE = out_EQ_MAKE_CODE
   mReport.EQ_MAKE_NAME = out_EQ_MAKE_NAME
   mReport.EQ_MODEL_CODE = out_EQ_MODEL_CODE
   mReport.EQ_MODEL_NAME = out_EQ_MODEL_NAME

   Call SetFormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   ReDim pData(CONST_COL_COUNT - 1)

   For i = 1 To val(out_row_count)
      pData(CONST_ROW_COUNT) = out_row_count
      pData(CONST_DOC_ID) = Trim$(GetParam(out_DOC_ID, lng_DOC_ID, blnEOF))
      pData(CONST_CLOSE_DATE) = ThaiDate(Trim$(GetParam(out_CLOSE_DATE, lng_CLOSE_DATE, blnEOF)))
      pData(CONST_FLAG_FOR_JOB) = Trim$(GetParam(out_FLAG_FOR_JOB, lng_FLAG_FOR_JOB, blnEOF))
      pData(CONST_DOC_NO) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      pData(CONST_METER_DEFINE) = Trim$(GetParam(out_METER_DEFINE, lng_METER_DEFINE, blnEOF))
      pData(CONST_METER_ACTUAL) = Trim$(GetParam(out_METER_ACTUAL, lng_METER_ACTUAL, blnEOF))
      pData(CONST_SUM_PETROL) = Format_Number(Trim$(GetParam(out_SUM_PETROL, lng_SUM_PETROL, blnEOF)))
      pData(CONST_SUM_PART) = Format_Number(Trim$(GetParam(out_SUM_PART, lng_SUM_PART, blnEOF)))
      pData(CONST_SUM_LABOUR) = Format_Number(Trim$(GetParam(out_SUM_LABOUR, lng_SUM_LABOUR, blnEOF)))
      pData(CONST_SUM_PRIVATE) = Format_Number(Trim$(GetParam(out_SUM_PRIVATE, lng_SUM_PRIVATE, blnEOF)))
      pData(CONST_SERVICE_CODE) = Trim$(GetParam(out_SERVICE_CODE, lng_SERVICE_CODE, blnEOF))
      pData(CONST_OPERATE_NAME) = Trim$(GetParam(out_OPERATE_NAME, lng_OPERATE_NAME, blnEOF))

      Call GetData(pData)
      Call PrintDetail(i)

   Next
   Call PrintTotal
   
   mblLastPage = True
   
   mVSP.EndDoc
   
   Call PrintOverlayPageNo(mVSP)
   
   Preview_Report = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Sub SetFormatPage()
On Error GoTo ErrHandle

   With mVSP
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .PaperSize = pprA4
      .Orientation = orLandscape
      .TableBorder = tbNone
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormatPage")
   err.Raise gErrhandler.LastErrNo, "SetFormatPage", gErrhandler.LastErrMsg
End Sub
Private Sub PrintHeaderReport()
On Error GoTo ErrHandle

Dim sCaption1 As String
Dim sCaption2 As String
Dim sCaption3 As String
Dim sCaption4 As String
Dim sCaption5 As String
Dim CurX As Long
Dim curY As Long

   curY = 720
   CurX = 752
   sCaption1 = "รายงานประวัติการบริการหล่อลื่น/ซ่อมบำรุง/ซ่อมปรับปรุงสภาพรายเครื่องจักรกล"
   'sCaption2 = "หน้าที่" & mVSP.CurrentPage
   sCaption3 = "วันที่แล้วเสร็จ " & mPara("DATE_FROM") & " ถึง " & mPara("DATE_TO")
   sCaption4 = "วันที่พิมพ์: " & Left$(mPara("DATETIME"), 16)
   sCaption5 = mBudgetEquipTypeDesc
   
   With mVSP
      
      .FontName = G_FONTNAMEHEADER
      .TableBorder = tbNone
      .currentX = CurX
      .currentY = curY
'บรรทัดที่1
      .TextAlign = taLeftTop
      .FontBold = False
      .FontSize = SizeFontHead
      .Text = ""

      .FontBold = True
      .FontSize = SizeFontHead
      .TextAlign = taCenterTop
      .Text = sCaption1
      
      .TextAlign = taRightTop
      .FontSize = SizeFontHead2
      .FontBold = False
      .Text = "" & vbCrLf
'บรรทัดที่2
      .TextAlign = taLeftTop
      .FontBold = False
      .FontSize = SizeFontHead2
      .Text = sCaption5
      
      .TextAlign = taCenterTop
      .FontBold = True
      .FontSize = SizeFontHead
      .Text = sCaption3
      
      .TextAlign = taRightTop
      .FontBold = False
      .FontSize = SizeFontHead2
      .Text = sCaption4 & vbCrLf
   
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub
Private Sub PrintCondition(ByVal OrgCode As String, ByVal OrgName As String, ByVal DohNo As String, ByVal EqTypeName As String, ByVal eqmakename As String, ByVal eqmodelname As String)
On Error GoTo ErrHandle

Dim const_format As String
Dim const_format2 As String
Dim sCaption1 As String
Dim sCaption2 As String
   const_format = "<60|>40" & VSP_NEW_LINE
   const_format2 = "<80|<65|<75|<45" & VSP_NEW_LINE
   sCaption1 = "ศูนย์เครื่องจักรกล " & OrgCode & " : " & OrgName & "|"
   sCaption2 = "รหัสเครื่องจักร " & DohNo & "|ประเภท " & EqTypeName & "|ยี่ห้อ " & eqmakename & "|รุ่น " & eqmodelname
   With mVSP
      .FontBold = False
      .FontSize = SizeFontCondition
      .TableBorder = tbNone
      Call .AddTable(const_format, "", sCaption1, mCol, , , , , , True)
      Call .AddTable(const_format2, "", sCaption2, mCol, , , , , , True)
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCondition")
   err.Raise gErrhandler.LastErrNo, "PrintCondition", gErrhandler.LastErrMsg
End Sub
Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim lngstartY As Long
Dim sCaption As String
With mVSP
   lngstartY = .currentY
   mVSP.TableBorder = tbColumns
   mVSP.FontSize = SizeFontTable
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   
 '##########Line1##############
   sCaption = "ลำดับ|วันที่แล้วเสร็จ|หล่อลื่น/ซ่อม|เลขที่|มิเตอร์|มิเตอร์เข้า|ค่าน้ำมันหล่อลื่น"
   sCaption = sCaption & "|ค่าอะไหล่|ค่าแรง|ค่าจ้าง|รหัสบริการ|ศูนย์เครื่องจักรกลที่"
   Call mVSP.AddTable(CONST_FORMAT_TABLE, "", sCaption, mCol, , , , , , True)
 '##########Line2#############
   sCaption = "ที่|||พ.6-08,พ.6-01|ที่กำหนด|บริการ/ซ่อม|(บาท)"
   sCaption = sCaption & "|และวัสดุ|(บาท)|(บาท)||ให้บริการ" & VSP_NEW_LINE
   Call mVSP.AddTable(CONST_FORMAT_TABLE, "", sCaption, mCol, , , , , , True)
 '##########Line3#############
   sCaption = "||||(กม./ชม.)|(กม./ชม.)|"
   sCaption = sCaption & "|(บาท)||||" & VSP_NEW_LINE
   Call mVSP.AddTable(CONST_FORMAT_TABLE, "", sCaption, mCol, , , , , , True)
     .DrawLine mVSP.MarginLeft, lngstartY, mVSP.MarginLeft, mVSP.currentY
   .DrawLine mVSP.PageWidth - mVSP.MarginRight, lngstartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   
 
   mVSP.TableBorder = tbNone
End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub
Private Sub GetData(pData() As String)
On Error GoTo ErrHandle

   mReport.DOC_ID = pData(CONST_DOC_ID)
   mReport.CLOSE_DATE = pData(CONST_CLOSE_DATE)
   'Select Case pData(CONST_FLAG_FOR_JOB)
   '   Case "L"
   '      mReport.FLAG_FOR_JOB = "หล่อลื่น"
   '   Case "R"
   '      mReport.FLAG_FOR_JOB = "ซ่อมบำรุง"
   '   Case "O"
   '      mReport.FLAG_FOR_JOB = "ซ่อมปรับปรุงสภาพ"
   'End Select
   mReport.FLAG_FOR_JOB = GetFlagForJobDesc(pData(CONST_FLAG_FOR_JOB))
   mReport.DOC_NO = pData(CONST_DOC_NO)
   mReport.METER_DEFINE = pData(CONST_METER_DEFINE)
   mReport.METER_ACTUAL = pData(CONST_METER_ACTUAL)
   mReport.SUM_PETROL = pData(CONST_SUM_PETROL)
   mReport.SUM_PART = pData(CONST_SUM_PART)
   mReport.SUM_LABOUR = pData(CONST_SUM_LABOUR)
   mReport.SUM_PRIVATE = pData(CONST_SUM_PRIVATE)
   mReport.SERVICE_CODE = pData(CONST_SERVICE_CODE)
   mReport.OPERATE_NAME = pData(CONST_OPERATE_NAME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub
Private Sub PrintDetail(ByVal index As Long)
On Error GoTo ErrHandle

Dim sDetail As String
Dim sTotal As String
Dim curY As Long
Dim Sum As Long
Dim StartCurXDrawLine As Long

   Total_Sum_Labour = Total_Sum_Labour + CLng(mReport.SUM_LABOUR)
   Total_Sum_Part = Total_Sum_Part + CLng(mReport.SUM_PART)
   Total_Sum_Petrol = Total_Sum_Petrol + CLng(mReport.SUM_PETROL)
   Total_Sum_Private = Total_Sum_Private + CLng(mReport.SUM_PRIVATE)
   
   sDetail = str(index) & "|" & mReport.CLOSE_DATE & "|" & mReport.FLAG_FOR_JOB & "|" & mReport.DOC_NO & "|" & mReport.METER_DEFINE
   sDetail = sDetail & "|" & mReport.METER_ACTUAL & "|" & mReport.SUM_PETROL & "|" & mReport.SUM_PART & "|" & mReport.SUM_LABOUR
   sDetail = sDetail & "|" & mReport.SUM_PRIVATE & "|" & mReport.SERVICE_CODE & "|" & mReport.OPERATE_NAME
   
   With mVSP
   
   .FontSize = SizeFontDetail
   .FontBold = False
   .TableBorder = tbNone
   StartCurXDrawLine = .MarginLeft
'   CurY = .currentY
   Call .AddTable(CONST_FORMAT_DETAIL, "", sDetail, mCol, , , , , , True)
'   const_highfont = .currentY - CurY
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub
Private Sub PrintTotal()
On Error GoTo ErrHandle

Dim sTotal As String
Dim sTotalAll As String
Dim StartCurXDrawLine As Long
Dim EndCurXDrawLine As Long
Dim const_format As String

'^10|^20|^25|^25|^20|^20|^25|^25|^25|^25|^15|^30;
'^579|^1157|^1447|^1447|^1157|^1157|^1447|^1447|^1447|^1447|^868|^1736.15094339623;
   const_format = "^10|^20|<25|<25|>20|<20|>25|>25|>25|>25|>15|<30" & VSP_NEW_LINE
   Total_All = Total_Sum_Labour + Total_Sum_Part + Total_Sum_Petrol + Total_Sum_Private
   sTotal = "|||||รวม|" & Format_Number(str(Total_Sum_Petrol)) & "|" & Format_Number(str(Total_Sum_Part)) & "|"
   sTotal = sTotal & Format_Number(str(Total_Sum_Labour)) & "|" & Format_Number(str(Total_Sum_Private)) & "||"
   sTotalAll = "|||||รวมทั้งหมด||||" & Format_Number(str(Total_All)) & "||"
   With mVSP
      .FontBold = True
      .FontSize = SizeFontDetail
      .TableBorder = tbNone
      StartCurXDrawLine = .MarginLeft + 579 + 1157 + 1447 + 1447 + 1157 + 1157
      EndCurXDrawLine = .PageWidth - .MarginRight - 1736.15 - 868
      Call .DrawLine(StartCurXDrawLine, .currentY, EndCurXDrawLine, .currentY)
      Call .AddTable(const_format, "", sTotal, mCol, , , , , , True)
      Call .DrawLine(StartCurXDrawLine, .currentY, EndCurXDrawLine, .currentY)
      Call .AddTable(const_format, "", sTotalAll, mCol, , , , , , True)
      StartCurXDrawLine = StartCurXDrawLine + 1447 + 1447 + 1447
      Call .DrawLine(StartCurXDrawLine, .currentY, EndCurXDrawLine, .currentY)
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub
Private Sub PrintFooter()
On Error GoTo ErrHandle

Dim sCaption1 As String
Dim sCaption2 As String
Dim sCaption3 As String
Dim CurX As Long
Dim curY As Long
Dim StartX As Long
Dim startY As Long

   sCaption1 = "รหัสรายงาน: " & SCREEN_ID
   sCaption2 = "กรมทางหลวง"
   sCaption3 = "ผู้พิมพ์: " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   With mVSP
'*************************************************
      curY = .currentY  'เก็บค่า y
      CurX = .currentX  'เก็บค่า x
'*************************************************
      startY = .PageHeight - .MarginBottom
      StartX = .MarginLeft
      .currentY = startY
      .currentX = StartX
      .FontSize = SizeFontFooter
      .FontBold = False
      Call .DrawLine(StartX, startY, .PageWidth - .MarginRight, startY)
      .TextAlign = taLeftBottom
      .Text = sCaption1
      .TextAlign = taCenterBottom
      .Text = sCaption2
      .TextAlign = taRightBottom
      .Text = sCaption3
'*************************************************
      .currentY = curY  'คืนค่า y
      .currentX = CurX  'คืนค่า x
'*************************************************
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintFooter")
   err.Raise gErrhandler.LastErrNo, "PrintFooter", gErrhandler.LastErrMsg
End Sub



