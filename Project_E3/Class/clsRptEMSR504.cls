VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR504"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR504"
Private Const SCREEN_ID As String = "EMSR504"
Private Const REPORT_NAME As String = "รายงานสรุปแผนการซ่อมปรับปรุงสภาพที่ได้รับการอนุมัติ แยกตามหน่วยงานที่ซ่อม"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mOverleyY As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean

Private Type TypeMachine


   No As String            'ลำดับที่
   ORG_CODE_SCODE As String
   ORG_NAME As String
   OWNER_ORG_CODE As String
   DOH_NO As String
   EQ_TYPE_CODE As String
   EQ_TYPE_NAME As String
   EQ_CAP_NAME As String
   EQ_MAKE_MODEL As String
   START_YEAR As String
   METER As String
   EXCEED As String
   EFFORT As String
   EST_REPAIR_EXPENSE As String
   EST_PART_EXPENSE As String
   Status As String
   ORG_CODE_REPAIR As String
'   APPROVE_DATE As String
'   FLAG_YEARLY As String
   total As String               'รวม
End Type
Private mReport() As TypeMachine

Private total_no As Double
Private total_EST_REPAIR_EXPENSE As Double
Private total_EST_PART_EXPENSE As Double
Private total_total_EST_REPAIR_EXPENSE As Double
Private total_total_EST_PART_EXPENSE As Double
Private total_total As Double
Private iNocount As Long
Private Total_iNocount As Long
Private Total_iNocount0 As Long
Private lngTextHeight As Long
Private mDefineAge As String

Private Const CONST_MAX_ROW = 30
Private lngStartCurrentX As Double
Private lngStartCurrentY As Double

Private Const CONST_COL_COUNT = 19
Private Const CONST_NO = 0             'ลำดับที่
Private Const CONST_ORG_CODE_SCODE = 1   'รหัสประเภทเครื่องจักรกล
Private Const CONST_ORG_NAME = 2   'ชื่อประเภทเครื่องจักรกล
Private Const CONST_OWNER_ORG_CODE = 3    'รหัสสมรรถนะเครื่องจักรกล (ชนิด / ขนาด) : ยังไม่แน่ว่าใช่เปล่านะ
Private Const CONST_DOH_NO = 4     'จำนวนที่ขอซ่อม
Private Const CONST_EQ_TYPE_NAME = 5   'ประมาณราคาค่าจ้างซ่อม
Private Const CONST_EQ_CAP_NAME = 6     'ประมาณราคาค่าอะไหล่
Private Const CONST_EQ_MAKE_MODEL = 7                'รวม
Private Const CONST_START_YEAR = 8
Private Const CONST_METER = 9
Private Const CONST_EXCEED = 10
Private Const CONST_EFFORT = 11
Private Const CONST_EST_REPAIR_EXPENSE = 12
Private Const CONST_EST_PART_EXPENSE = 13
Private Const CONST_STATUS = 14
Private Const CONST_ORG_CODE_REPAIR = 15
Private Const CONST_TOTAL = 16
Private Const CONST_COUNT = 17
Private Const CONST_EQ_TYPE_CODE = 18


'Private Const CONST_FORMAT_TABLE = "^20|^20|^60|^40|^30|^40|^40|^50;"
Private Const CONST_FORMAT_HEADER_REPORT = "<60|^20|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT1 = "<10 |^80|>10" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<30|^35|>35" & VSP_NEW_LINE

Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_ORG1 = "^5|^8|^8|^8|^17|^6|^6|^6|^8|^18|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_ORG2 = "^5|^8|^8|^8|^17|^6|^6|^6|^8|^10|^8|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_DETAIL_ORG = "^5|^8|^8|^8|<17|^6|^6|^6|^8|>10|>8|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_EQ1 = "^5|^8|^10|^8|^17|^5|^6|^5|^8|^18|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_EQ2 = "^5|^8|^10|^8|^17|^5|^6|^5|^8|^10|^8|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_DETAIL_EQ = "^5|^8|<10|^8|<17|^5|^6|^5|^8|>10|>8|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_TOTAL = "^46|^26|>10|>8|^10" & VSP_NEW_LINE

Private mblLastPage As Boolean

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mPara = New Collection
   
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
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub

Private Function Preview_Report(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long

Dim in_PLAN_OWNER_ORG As String
Dim in_BUDGET_YEAR As String
Dim in_ORG_CODE_SCODE_FROM As String
Dim in_ORG_CODE_SCODE_TO As String
Dim IN_EQ_TYPE_CODE_FROM As String
Dim IN_EQ_TYPE_CODE_TO As String
Dim in_STATUS As String
Dim in_FLAG_ONWER_REPAIR As String
Dim in_FLAG_ORDER As String

Dim out_COUNT As Long
Dim out_ORG_CODE_SCODE As String
Dim out_ORG_NAME As String
Dim out_OWNER_ORG_CODE  As String
Dim out_doh_no As String
Dim out_EQ_TYPE_CODE As String
Dim out_EQ_TYPE_NAME As String
Dim out_EQ_CAP_NAME As String
Dim out_EQ_MAKE_MODEL As String
Dim out_START_YEAR As String
Dim out_METER As String
Dim out_EXCEED As String
Dim out_EFFORT As String
Dim out_EST_REPAIR_EXPENSE As String
Dim out_EST_PART_EXPENSE As String
Dim out_status As String
Dim out_ORG_CODE_REPAIR As String
'Dim out_APPROVE_DATE As String
'Dim out_FLAG_YEARLY As String

Dim lng_ORG_CODE_SCODE As Long
Dim lng_ORG_NAME As Long
Dim lng_OWNER_ORG_CODE As Long
Dim lng_doh_no As Long
Dim lng_EQ_TYPE_CODE As Long
Dim lng_EQ_TYPE_NAME As Long
Dim lng_EQ_CAP_NAME As Long
Dim lng_EQ_MAKE_MODEL As Long
Dim lng_START_YEAR As Long
Dim lng_METER As Long
Dim lng_EXCEED As Long
Dim lng_EFFORT As Long
Dim lng_EST_REPAIR_EXPENSE As Long
Dim lng_EST_PART_EXPENSE As Long
Dim lng_STATUS As Long
Dim lng_ORG_CODE_REPAIR As Long
'Dim lng_APPROVE_DATE As Long
'Dim lng_FLAG_YEARLY As Long

'Dim OUT_ROW_COUNT As Long         'row count


Dim ServiceName As String
Dim blnEOF As Boolean


   Preview_Report = False
   
   in_PLAN_OWNER_ORG = "2"
   in_STATUS = "A"
   in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
   IN_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
   IN_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
   in_ORG_CODE_SCODE_FROM = Trim$(Replace(mPara("ORG_CODE_SCODE_FROM"), "-", ""))
   in_ORG_CODE_SCODE_TO = Trim$(Replace(mPara("ORG_CODE_SCODE_TO"), "-", ""))
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then  ' หน่วยงาน
   in_FLAG_ORDER = "2"
Else
   in_FLAG_ORDER = "1"
End If
If Trim$(mPara("FLAG_ONWER_REPAIR")) = "0" Then
      in_FLAG_ONWER_REPAIR = "Y"
   ElseIf Trim$(mPara("FLAG_ONWER_REPAIR")) = "1" Then
      in_FLAG_ONWER_REPAIR = "N"

   End If
'   If Trim$(mPara("REPAIR")) = "REPAIR_OWN" Then  ' หน่วยงาน
'   in_FLAG_ONWER_REPAIR = "Y"
'Else
'   in_FLAG_ONWER_REPAIR = "N"
'End If
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_ORDER", in_FLAG_ORDER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_ONWER_REPAIR", in_FLAG_ONWER_REPAIR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PLAN_OWNER_ORG", in_PLAN_OWNER_ORG) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", in_STATUS) Then GoTo BEFORE_EXIT
   
   If in_ORG_CODE_SCODE_FROM <> "_____" And in_ORG_CODE_SCODE_TO <> "_____" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_SCODE_FROM", in_ORG_CODE_SCODE_FROM) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_SCODE_TO", in_ORG_CODE_SCODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If IN_EQ_TYPE_CODE_FROM <> "" And IN_EQ_TYPE_CODE_TO <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_FROM", IN_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", IN_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   
   ServiceName = "E5_SrhPlanRepairApp"
   If Not CallService(gSASc, ServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
      'GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   out_ORG_CODE_SCODE = SASDGetValue(gSASc, rcode, "ORG_CODE_SCODE")
   out_ORG_NAME = SASDGetValue(gSASc, rcode, "ORG_NAME")
   out_OWNER_ORG_CODE = SASDGetValue(gSASc, rcode, "OWNER_ORG_CODE")
   out_doh_no = SASDGetValue(gSASc, rcode, "DOH_NO")
   out_EQ_TYPE_CODE = SASDGetValue(gSASc, rcode, "EQ_TYPE_CODE")
   out_EQ_TYPE_NAME = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
   out_EQ_CAP_NAME = SASDGetValue(gSASc, rcode, "EQ_CAP_NAME")
   out_EQ_MAKE_MODEL = SASDGetValue(gSASc, rcode, "EQ_MAKE_MODEL")
   out_START_YEAR = SASDGetValue(gSASc, rcode, "START_YEAR")
   out_METER = SASDGetValue(gSASc, rcode, "METER")
   out_EXCEED = SASDGetValue(gSASc, rcode, "EXCEED")
   out_EFFORT = SASDGetValue(gSASc, rcode, "EFFORT")
   out_EST_REPAIR_EXPENSE = SASDGetValue(gSASc, rcode, "EST_REPAIR_EXPENSE")
   out_EST_PART_EXPENSE = SASDGetValue(gSASc, rcode, "EST_PART_EXPENSE")
   out_ORG_CODE_REPAIR = SASDGetValue(gSASc, rcode, "ORG_CODE_REPAIR")
   

   lngRowCount = val(SASDGetValue(gSASc, rcode, ROW_COUNT))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim mReport(1) As TypeMachine

   lng_ORG_CODE_SCODE = 1
   lng_ORG_NAME = 1
   lng_OWNER_ORG_CODE = 1
   lng_doh_no = 1
   lng_EQ_TYPE_CODE = 1
   lng_EQ_TYPE_NAME = 1
   lng_EQ_CAP_NAME = 1
   lng_EQ_MAKE_MODEL = 1
   lng_START_YEAR = 1
   lng_METER = 1
   lng_EXCEED = 1
   lng_EFFORT = 1
   lng_EST_REPAIR_EXPENSE = 1
   lng_EST_PART_EXPENSE = 1
   lng_STATUS = 1
   lng_ORG_CODE_REPAIR = 1
   
   
   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 10
   mVSP.FontBold = G_FONTBOLDDETAIL

   For i = 1 To lngRowCount
      pData(CONST_NO) = i
      pData(CONST_ORG_CODE_SCODE) = Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF))
      pData(CONST_ORG_CODE_SCODE) = IIf(pData(CONST_ORG_CODE_SCODE) <> "", Format_OrgAddress(pData(CONST_ORG_CODE_SCODE), True), pData(CONST_ORG_CODE_SCODE))
      pData(CONST_DOH_NO) = Trim$(GetParam(out_doh_no, lng_doh_no, blnEOF))
      pData(CONST_DOH_NO) = IIf(pData(CONST_DOH_NO) <> "", Format_Machine(pData(CONST_DOH_NO), True), pData(CONST_DOH_NO))
      pData(CONST_EQ_TYPE_CODE) = GetParam(out_EQ_TYPE_CODE, lng_EQ_TYPE_CODE, blnEOF)
      pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(CONST_OWNER_ORG_CODE) = Trim$(GetParam(out_OWNER_ORG_CODE, lng_OWNER_ORG_CODE, blnEOF))
      pData(CONST_OWNER_ORG_CODE) = IIf(pData(CONST_OWNER_ORG_CODE) <> "", Format_OrgAddress(pData(CONST_OWNER_ORG_CODE), True), pData(CONST_OWNER_ORG_CODE))
      pData(CONST_EQ_TYPE_NAME) = GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF)
      pData(CONST_EQ_CAP_NAME) = GetParam(out_EQ_CAP_NAME, lng_EQ_CAP_NAME, blnEOF)
      pData(CONST_EQ_MAKE_MODEL) = GetParam(out_EQ_MAKE_MODEL, lng_EQ_MAKE_MODEL, blnEOF)
      pData(CONST_START_YEAR) = GetParam(out_START_YEAR, lng_START_YEAR, blnEOF)
      pData(CONST_METER) = GetParam(out_METER, lng_METER, blnEOF)
      pData(CONST_EXCEED) = GetParam(out_EXCEED, lng_EXCEED, blnEOF)
      pData(CONST_EFFORT) = GetParam(out_EFFORT, lng_EFFORT, blnEOF)
      pData(CONST_EST_REPAIR_EXPENSE) = Format_Number(GetParam(out_EST_REPAIR_EXPENSE, lng_EST_REPAIR_EXPENSE, blnEOF), 2, False)
      pData(CONST_EST_PART_EXPENSE) = Format_Number(GetParam(out_EST_PART_EXPENSE, lng_EST_PART_EXPENSE, blnEOF), 2, False)
      pData(CONST_STATUS) = GetParam(out_status, lng_STATUS, blnEOF)
      pData(CONST_ORG_CODE_REPAIR) = GetParam(out_ORG_CODE_REPAIR, lng_ORG_CODE_REPAIR, blnEOF)
      pData(CONST_ORG_CODE_REPAIR) = IIf(pData(CONST_ORG_CODE_REPAIR) <> "", Format_OrgAddress(pData(CONST_ORG_CODE_REPAIR), True), pData(CONST_ORG_CODE_REPAIR))
      pData(CONST_EQ_TYPE_CODE) = Trim$(Left$(pData(CONST_DOH_NO), 2))
      
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
      If Trim$(pData(CONST_ORG_CODE_REPAIR)) <> Trim$(mReport(1).ORG_CODE_REPAIR) Then
         Total_iNocount0 = iNocount
         iNocount = 0
         
      End If
      Total_iNocount = Total_iNocount0
   Else  ' ประเภท
      If Trim$(mID$(pData(CONST_DOH_NO), 1, 2)) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
         Total_iNocount0 = iNocount
         iNocount = 0
         
      End If
    Total_iNocount = Total_iNocount0
      
   End If
   
   iNocount = iNocount + 1
   pData(CONST_NO) = iNocount

   Call GetData(pData)

   Call PrintDetail(i)
   total_total = total_total + 1
  
   Next
   Total_iNocount = iNocount
   Call PrintTotal
   Call PrintTotalAll

   
   mblLastPage = True
   
   mVSP.EndDoc
         Call PrintOverlayPageNo(mVSP, , mOverleyY)
   Preview_Report = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function



Private Sub PrintHeaderReport()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String
Dim sCaption3 As String, sCaption4 As String
Dim sCaption5 As String
Dim sHeader As String


   sCaption1 = "|" & REPORT_NAME & " ประจำปีงบประมาณ" & space$(2) & mPara("BUDGET_YEAR") & "|" & VSP_NEW_LINE
   sCaption2 = "||วันที่พิมพ์ :" & space$(2) & Left$(mPara("DATETIME"), 16) & VSP_NEW_LINE
   
   

With mVSP
      
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP  ' 16
      .FontBold = G_FONTBOLDTOP
      .TableBorder = tbNone
     
     
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT1, "", sCaption1, mCol, , , , , False, True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable
       
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT2, "", sCaption2, mCol, , , , , , True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 1)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 1)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable
     
         
     .FontSize = lngFSize
     .FontBold = blnFBold
     .TableBorder = tblBorder

End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub



'Private Sub PrintHeaderReport()
'On Error GoTo ErrHandle
'Dim blnFBold As Boolean
'Dim lngFSize As Long
'Dim tblBorder As TableBorderSettings
'Dim sCaption1 As String, sCaption2 As String
'Dim sCaption3 As String, sCaption4 As String
'Dim sCaption5 As String
'Dim sHeader As String
'
'
'sCaption1 = "รายงานสรุปแผนการซ่อมปรับปรุงสภาพที่ได้รับการอนุมัติ แยกตามหน่วยงานที่ซ่อม ประจำปี " & mPara("BUDGET_YEAR")
'
'sCaption2 = "หน้าที่ " & mVSP.CurrentPage
''sCaption3 = "เครื่องจักรกลที่ได้รับอนุมัติให้จำหน่ายจากคณะกรรมการบริหารฯ " & mDefineAge & " เท่า "
'sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
''sCaption5 = "ครั้งที่ " & mPara("TIMES_NO") & "/" & mPara("BUDGET_YEAR") & " วันที่อนุมัติ " & ThaiShortDate(sAPPROVE_DATE)
'   With mVSP
'
'     lngFSize = .FontSize
'     blnFBold = .FontBold
'     tblBorder = .TableBorder
'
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
''     .FontSize = G_FONTSIZETOP  ' 16
''     .FontBold = True
''     .TextAlign = taCenterTop
''     .Text = sCaption3
'     .FontSize = G_FONTSIZEHEADER  '14
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption4 & vbCrLf
'      '=================  New Line ==================
''     .FontSize = G_FONTSIZETOP  ' 16
''     .FontBold = True
''     .TextAlign = taCenterTop
''     .Text = sCaption5 & vbCrLf
'
'      'Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "||;", mCol)
'
'     .FontSize = lngFSize
'     .FontBold = blnFBold
'     .TableBorder = tblBorder
'
'End With
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
'   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
'End Sub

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
   .FontSize = 12 'G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   .FontBold = False
   
   If Trim$(mPara("ORG_CODE_SCODE_FROM")) <> gConstOrgAddressFormat Then
      sCaption1 = "เงื่อนไข : หน่วยงาน จาก : " & Trim$(mPara("ORG_CODE_SCODE_FROM")) & " : " & Trim$(mPara("ORG_NAME_FROM"))
      sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("ORG_CODE_SCODE_TO")) & " : " & Trim$(mPara("ORG_NAME_TO"))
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
      sCaption3 = "แบ่งตาม : หน่วยงาน"
   Else
      sCaption3 = "แบ่งตาม : รหัสประเภทเครื่องจักรกล"
   End If
   If Trim$(mPara("FLAG_ONWER_REPAIR")) = "0" Then
      sCaption3 = sCaption3 & "   แยกตาม : ซ่อมเอง"
   ElseIf Trim$(mPara("FLAG_ONWER_REPAIR")) = "1" Then
   
      sCaption3 = sCaption3 & "   แยกตาม : หน่วยงานอื่นซ่อม"
   Else
      sCaption3 = sCaption3 & "   แยกตาม : ทั้งหมด"
   End If
   
   
   If sFlag = True Then
      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption1 & "||" & VSP_NEW_LINE, mCol)
   End If
   If Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "" Then Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption2 & "||" & VSP_NEW_LINE, mCol)
   Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption3 & "||" & VSP_NEW_LINE, mCol)
   
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder

End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderCondition")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderCondition", gErrhandler.LastErrMsg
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
   sCaption = "ลำดับ|หมายเลข|"
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      sCaption = sCaption & "ประเภท|"
   Else
      sCaption = sCaption & "หน่วยงาน|"
   End If
   
   sCaption = sCaption & "หน่วยงาน|ยี่ห้อ-รุ่น|เริ่ม |"
   sCaption = sCaption & "มิเตอร์|เกินอายุ|เวลาทำการ|ค่าใช้จ่ายการซ่อม (บาท)|หน่วยงาน " & VSP_NEW_LINE
  
  If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      Call .AddTable(CONST_FORMAT_TABLE_EQ1, sHeader, sCaption, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_EQ1, 10, 10)

   Else
      Call .AddTable(CONST_FORMAT_TABLE_ORG1, sHeader, sCaption, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_ORG1, 10, 10)

   End If
  
  'Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE1, 9, 9)

   
   '########################  Line 2 ##################################
  .TableBorder = tbColumns
   sCaption = "ที่|เครื่องจักร|"
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      sCaption = sCaption & "เครื่องจักรกล|"
      Else
      sCaption = sCaption & "ที่ซ่อมปรับปรุงสภาพ|"
   End If
   sCaption = sCaption & "ต้นสังกัด|(MODEL)|ใช้งาน|(กม./ชม.)|(ปี)|(คน/วัน)|ค่าจ้างซ่อม|ค่าอะไหล่|ผู้ทำแผน" & VSP_NEW_LINE
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      Call .AddTable(CONST_FORMAT_TABLE_EQ2, sHeader, sCaption, mCol)
   Else
      Call .AddTable(CONST_FORMAT_TABLE_ORG2, sHeader, sCaption, mCol)
   End If
   
'   '########################  Line 3 ##################################
'  .TableBorder = tbColumns
'   sCaption = "|||||||คน/วัน|||;"
'
'   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
'      Call .AddTable(CONST_FORMAT_TABLE_EQ2, sHeader, sCaption, mCol)
'   Else
'      Call .AddTable(CONST_FORMAT_TABLE_ORG2, sHeader, sCaption, mCol)
'   End If
   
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
   err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

Private Sub SET_FormatPage()
On Error GoTo ErrHandle

   With mVSP
      .PaperSize = pprA4
      .Orientation = orLandscape
      
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      .TableBorder = tbNone
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_FORMATPAGE")
   err.Raise gErrhandler.LastErrNo, "SET_FORMATPAGE", gErrhandler.LastErrMsg
End Sub

Private Sub GetData(pData() As String)
On Error GoTo ErrHandle

   mReport(0).No = mReport(1).No
   mReport(0).ORG_CODE_SCODE = mReport(1).ORG_CODE_SCODE
   mReport(0).ORG_NAME = mReport(1).ORG_NAME
   mReport(0).OWNER_ORG_CODE = mReport(1).OWNER_ORG_CODE
   mReport(0).DOH_NO = mReport(1).DOH_NO
   mReport(0).EQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
   mReport(0).EQ_TYPE_NAME = mReport(1).EQ_TYPE_NAME
   mReport(0).EQ_CAP_NAME = mReport(1).EQ_CAP_NAME
   mReport(0).EQ_MAKE_MODEL = mReport(1).EQ_MAKE_MODEL
   mReport(0).START_YEAR = mReport(1).START_YEAR
   mReport(0).METER = mReport(1).METER
   mReport(0).EXCEED = mReport(1).EXCEED
   mReport(0).EFFORT = mReport(1).EFFORT
   mReport(0).EST_REPAIR_EXPENSE = mReport(1).EST_REPAIR_EXPENSE
   mReport(0).EST_PART_EXPENSE = mReport(1).EST_PART_EXPENSE
   mReport(0).Status = mReport(1).Status
   mReport(0).ORG_CODE_REPAIR = mReport(1).ORG_CODE_REPAIR
'   mReport(0).APPROVE_DATE = mReport(1).APPROVE_DATE
'   mReport(0).FLAG_YEARLY = mReport(1).FLAG_YEARLY
'
     

   mReport(1).No = pData(CONST_NO)
   mReport(1).ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   mReport(1).ORG_NAME = pData(CONST_ORG_NAME)
   mReport(1).OWNER_ORG_CODE = pData(CONST_OWNER_ORG_CODE)
   mReport(1).DOH_NO = pData(CONST_DOH_NO)
   mReport(1).EQ_TYPE_CODE = pData(CONST_EQ_TYPE_CODE)
   mReport(1).EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
   mReport(1).EQ_CAP_NAME = pData(CONST_EQ_CAP_NAME)
   mReport(1).EQ_MAKE_MODEL = pData(CONST_EQ_MAKE_MODEL)
   mReport(1).START_YEAR = pData(CONST_START_YEAR)
   mReport(1).METER = pData(CONST_METER)
   mReport(1).EXCEED = pData(CONST_EXCEED)
   mReport(1).EFFORT = pData(CONST_EFFORT)
   mReport(1).EST_REPAIR_EXPENSE = pData(CONST_EST_REPAIR_EXPENSE)
   mReport(1).EST_PART_EXPENSE = pData(CONST_EST_PART_EXPENSE)
   mReport(1).Status = pData(CONST_STATUS)
   mReport(1).ORG_CODE_REPAIR = pData(CONST_ORG_CODE_REPAIR)
'   mReport(1).APPROVE_DATE = pData(CONST_APPROVE_DATE)
'   mReport(1).FLAG_YEARLY = pData(CONST_FLAG_YEARLY)

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub
Private Sub PrintDetail(ByVal index As Long)
On Error GoTo ErrHandle

Dim sCaption As String
Dim sDetail As String
Dim sHeader As String
Dim startY As Long
Dim lngMaxRow As Long

   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then  ' เครื่องจักร
      sCaption = mReport(1).ORG_CODE_REPAIR & " : " & mReport(1).ORG_NAME
   Else
      sCaption = Trim$(mID$(mReport(1).DOH_NO, 1, 2)) & " : " & mReport(1).EQ_TYPE_NAME
   
   End If

   If index = 1 Then  '  แถวแรก
      mVSP.FontBold = True
      startY = mVSP.currentY
      Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||" & VSP_NEW_LINE, mCol)
      mVSP.FontBold = False
   Else
      
      If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'เครื่องจักร
         If Trim$(mReport(0).ORG_CODE_REPAIR) <> Trim$(mReport(1).ORG_CODE_REPAIR) Then
            Call PrintTotal
            total_EST_REPAIR_EXPENSE = 0
            total_EST_PART_EXPENSE = 0
            mVSP.FontBold = True
            Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_GROUP_TABLE, sCaption, mVSP.PageHeight - (mVSP.MarginBottom + 300))
            Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||" & VSP_NEW_LINE, mCol)
            mVSP.FontBold = False
         End If
      Else  ' ประเภท
         If Trim$(Left$(mReport(0).DOH_NO, 2)) <> Trim$(Left$(mReport(1).DOH_NO, 2)) Then
            'mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
            Call PrintTotal
            total_EST_REPAIR_EXPENSE = 0
            total_EST_PART_EXPENSE = 0
            mVSP.FontBold = True
            Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_GROUP_TABLE, sCaption, mVSP.PageHeight - (mVSP.MarginBottom + 300))
            Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||" & VSP_NEW_LINE, mCol)
            mVSP.FontBold = False
         End If
      End If
   End If
sDetail = mReport(1).No & "|" & mReport(1).DOH_NO
If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
   
   sCaption = mReport(1).EQ_TYPE_NAME
Else
   sCaption = mReport(1).ORG_CODE_REPAIR '& " : " & mReport(1).ORG_NAME
End If
sDetail = sDetail & "|" & sCaption & "|" & mReport(1).OWNER_ORG_CODE & "|"
'sDetail = sDetail & mReport(1).DOH_NO & "|" & mReport(1).EQ_MAKE_MODEL & "|"
sDetail = sDetail & mReport(1).EQ_MAKE_MODEL & "|"
sDetail = sDetail & mReport(1).START_YEAR & "|" & Format_Number(mReport(1).METER, 0, True) & "|"
sDetail = sDetail & mReport(1).EXCEED & "|" & Format_Number(mReport(1).EFFORT, 0, True) & "|"
sDetail = sDetail & Format_Number(mReport(1).EST_REPAIR_EXPENSE, 2, True) & "|"
sDetail = sDetail & Format_Number(mReport(1).EST_PART_EXPENSE, 2, True) & "|"
sDetail = sDetail & mReport(1).ORG_CODE_SCODE & "|" & VSP_NEW_LINE




   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL_EQ, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + 300))
      Call mVSP.AddTable(CONST_FORMAT_TABLE_DETAIL_EQ, sHeader, sDetail, mCol)
   Else
      Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL_ORG, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + 300))
      Call mVSP.AddTable(CONST_FORMAT_TABLE_DETAIL_ORG, sHeader, sDetail, mCol)
   End If


   total_EST_REPAIR_EXPENSE = total_EST_REPAIR_EXPENSE + val(Format_Number(mReport(1).EST_REPAIR_EXPENSE, 2, False))
   total_EST_PART_EXPENSE = total_EST_PART_EXPENSE + val(Format_Number(mReport(1).EST_PART_EXPENSE, 2, False))
   total_no = total_no + val(Format_Number(mReport(1).No, 2, False))
   total_total_EST_REPAIR_EXPENSE = total_total_EST_REPAIR_EXPENSE + val(Format_Number(mReport(1).EST_REPAIR_EXPENSE, 2, False))
   total_total_EST_PART_EXPENSE = total_total_EST_PART_EXPENSE + val(Format_Number(mReport(1).EST_PART_EXPENSE, 2, False))
   'total_total = total_total + CLng(mReport.total)


'   With mVSP
''*******************เก็บค่า*************************
'   blnFBold = .FontBold
'   lngFSize = .FontSize
'   tblBorder = .TableBorder
''***************************************************
'
'   .FontBold = False
'   .FontSize = 10
'   .TableBorder = tbNone
'   Call .AddTable(CONST_FORMAT_TABLE_DETAIL, "", sDetail, mCol)
'
''*******************คืนค่า**************************
'   .FontBold = blnFBold
'   .FontSize = lngFSize
'   .TableBorder = tblBorder
''***************************************************
'
'   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub
Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

   With mVSP
   
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   
      .FontName = G_FONTNAMEBOTTOM
      .FontSize = G_FONTSIZEBOTTOM
      .FontBold = G_FONTBOLDBOTTOM
      
      yy = mVSP.currentY
      XX = mVSP.currentX
      .currentX = mVSP.MarginLeft
      .currentY = mVSP.PageHeight - (mVSP.MarginBottom + 300)
      .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      .TextAlign = taLeftMiddle
      .Text = "รหัสรายงาน : " & SCREEN_ID
      .TextAlign = taCenterMiddle
      .Text = "กรมทางหลวง"
      .TextAlign = taRightMiddle
      .Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
      .currentX = XX
      .currentY = yy
      
'*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
      
   End With
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintFooter")
   err.Raise gErrhandler.LastErrNo, "PrintFooter", gErrhandler.LastErrMsg
End Sub


Private Sub PrintTotal()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sDetail As String
   sDetail = "|รวม " & CStr(Total_iNocount) & " รายการ|"
   sDetail = sDetail & Format_Number(CStr(total_EST_REPAIR_EXPENSE), 2, True) & "|" & Format_Number(CStr(total_EST_PART_EXPENSE), 2, True) & "|" & VSP_NEW_LINE
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   .FontBold = False
   .FontSize = 10
   .TableBorder = tbTopBottom
   
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_TOTAL, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + 300))
   
   Call .AddTable(CONST_FORMAT_TABLE_TOTAL, "", sDetail, mCol)

'*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub
Private Sub PrintTotalAll()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sDetail As String
  ' total_total = total_total
   sDetail = "|รวมทั้งสิ้น  " & Format_Number(CStr(total_total), 0, True) & " รายการ|"
   sDetail = sDetail & Format_Number(CStr(total_total_EST_REPAIR_EXPENSE), 2, True) & "|" & Format_Number(CStr(total_total_EST_PART_EXPENSE), 2, True) & "|" & VSP_NEW_LINE
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   .FontBold = False
   .FontSize = 10
   .TableBorder = tbTopBottom
   
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_TOTAL, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + 300))
   
   Call .AddTable(CONST_FORMAT_TABLE_TOTAL, "", sDetail, mCol)
   
'*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotalAll")
   err.Raise gErrhandler.LastErrNo, "PrintTotalAll", gErrhandler.LastErrMsg
End Sub

