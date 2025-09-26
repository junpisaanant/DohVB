VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR401"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSR401"
Private Const REPORT_NAME As String = "รายงานสรุปขอซ่อมเครื่องจักรกล/ ยานพาหนะ/ อุปกรณ์"
Private Const SCREEN_ID As String = "EMSR401"
Private mBudgetEquipTypeDesc As String
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private Const CONST_FORMAT_TABLE_HEAD = "  ^4|^8|^7|^6|^6|^6|^8|^6|^6|^8|^8|^8|^8|^11" & VSP_NEW_LINE '14 cols
Private Const CONST_FORMAT_TABLE_DETAIL = "^4|<8|<7|^6|^6|<6|<8|^6|^6|>8|>8|>8|>8|>11" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_TOTAL = " >4|<8|<7|^6|^6|<6|<8|^6|>6|>8|>8|>8|>8|>11" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT = "<20|^50|>30" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT = "<8|<92" & VSP_NEW_LINE
Private lngStartCurrentX As Double
Private lngStartCurrentY As Double
Private Const CONST_COL_COUNT = 16
Private Const CONST_NO = 0
Private Const CONST_REPAIR_REQ_DOC_NO = 1
Private Const CONST_REPAIR_REQ_STATUS = 2
Private Const CONST_DOH_NO = 3 'หมายเลขเครื่องจักรกล
Private Const CONST_IN_REPAIR_DATE = 4 'วันที่เข้าซ่อม
Private Const CONST_OUT_REPAIR_DATE = 5 'วันที่ซ่อมเสร็จ
Private Const CONST_REPAIR_TYPE_NAME = 6 'ประเภทการซ่อม
Private Const CONST_REPAIR_ORDER_DOC_NO = 7 'เลขที่ใบสั่งงาน
Private Const CONST_REPAIR_ORDER_STATUS = 8 'เลขที่ใบสั่งงาน
Private Const CONST_REPAIR_ORDER_START_DATE = 9 'วันที่เริ่มซ่อม
Private Const CONST_REPAIR_ORDER_END_DATE = 10 'วันที่แล้วเสร็จ
Private Const CONST_SUM_PART = 11 'รวมค่าอะไหล่
Private Const CONST_SUM_MANHOUR = 12 'รวมค่าแรง
Private Const CONST_SUM_PETROL = 13 'รวมค่าน้ำมัน
Private Const CONST_SUM_PRIVATE = 14 'รวมค่าจ้างเอกชน
Private Const CONST_TOTAL = 15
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

Private Sub ClearParam()
On Error GoTo ErrHandle
    Dim i As Integer
    For i = 1 To mPara.count
        mPara.Remove 1
    Next i
    Set mPara = Nothing
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

  Call ClearParam
   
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
'      Call PrintFooter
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
Dim data_pipe As String

Dim in_BUDGET_EQUIP_TYPE As String
Dim in_ORG_ID As String
Dim in_ORG_FULLCODE_FROM As String
Dim in_ORG_FULLCODE_TO As String
Dim in_date_from As String
Dim in_date_to As String
Dim in_DOC_NO As String
Dim in_DOC_NO_LIKE As String
Dim in_FLAG_COLLECT_OWER As String
Dim IN_EQ_TYPE_CODE_FROM As String
Dim IN_EQ_TYPE_CODE_TO As String
Dim in_DOH_NO As String
Dim in_FLAG_CLOSE_JOB_CANCEL As String

Dim out_REPAIR_REQ_DOC_NO As String
Dim out_REPAIR_REQ_STATUS As String
Dim out_doh_no As String
Dim out_in_repair_date As String
Dim out_OUT_REPAIR_DATE As String
Dim OUT_REPAIR_DATE As String
Dim out_REPAIR_TYPE_NAME As String
Dim out_REPAIR_ORDER_DOC_NO As String
Dim out_REPAIR_ORDER_STATUS As String
Dim out_REPAIR_ORDER_START_DATE As String
Dim out_REPAIR_ORDER_END_DATE As String
Dim out_SUM_PART As String
Dim out_SUM_MANHOUR As String
Dim out_SUM_PETROL As String
Dim out_SUM_PRIVATE As String

Dim lng_REPAIR_REQ_DOC_NO As Long
Dim lng_REPAIR_REQ_STATUS As Long
Dim lng_doh_no As Long
Dim lng_in_repair_date As Long
Dim lng_OUT_REPAIR_DATE As Long
Dim lng_REPAIR_TYPE_NAME As Long
Dim lng_REPAIR_ORDER_DOC_NO As Long
Dim lng_REPAIR_ORDER_STATUS As Long
Dim lng_REPAIR_ORDER_START_DATE As Long
Dim lng_REPAIR_ORDER_END_DATE As Long
Dim lng_SUM_PART As Long
Dim lng_SUM_MANHOUR As Long
Dim lng_SUM_PETROL As Long
Dim lng_SUM_PRIVATE As Long
Dim ServiceName As String
Dim blnEOF As Boolean
Dim dblTotal As Double
Dim dblSumToTal() As Double
   Preview_Report = False
   in_BUDGET_EQUIP_TYPE = Trim$(mPara("BUDGET_EQUIP_TYPE"))
   in_ORG_FULLCODE_FROM = Trim$(mPara("ORG_FULLCODE_FROM"))
   in_ORG_FULLCODE_TO = Trim$(mPara("ORG_FULLCODE_TO"))
   in_date_from = DateDMY2YMD(Trim$(mPara("DATE_FROM")))
   in_date_to = DateDMY2YMD(Trim$(mPara("DATE_TO")))
   in_DOC_NO = Trim$(mPara("DOC_NO"))
   in_DOC_NO_LIKE = Trim$(mPara("DOC_NO_LIKE"))
   in_FLAG_COLLECT_OWER = Trim$(mPara("FLAG_COLLECT_OWNER"))
   IN_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
   IN_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
   in_DOH_NO = Trim$(mPara("DOH_NO"))
   in_FLAG_CLOSE_JOB_CANCEL = Trim$(mPara("FLAG_CLOSE_JOB_CANCEL"))
   
   in_DOH_NO = Replace(in_DOH_NO, "-", "")
   in_ORG_FULLCODE_FROM = Replace(in_ORG_FULLCODE_FROM, "-", "")
   in_ORG_FULLCODE_TO = Replace(in_ORG_FULLCODE_TO, "-", "")
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If in_ORG_FULLCODE_FROM <> "" And Trim$(mPara("ORG_FULLCODE_FROM")) <> gConstOrgAddressFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_FROM", in_ORG_FULLCODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If in_ORG_FULLCODE_TO <> "" And Trim$(mPara("ORG_FULLCODE_TO")) <> gConstOrgAddressFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_TO", in_ORG_FULLCODE_TO) Then GoTo BEFORE_EXIT
   End If
      If IN_EQ_TYPE_CODE_FROM <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_FROM", IN_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If IN_EQ_TYPE_CODE_TO <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", IN_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   If in_DOH_NO <> "" And Trim(mPara("DOH_NO")) <> gConstMachineFormat9 And Trim(mPara("DOH_NO")) <> gConstMachineFormat8 Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", in_DOH_NO) Then GoTo BEFORE_EXIT
   End If
   If in_FLAG_CLOSE_JOB_CANCEL <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_CLOSE_JOB_CANCEL", in_FLAG_CLOSE_JOB_CANCEL) Then GoTo BEFORE_EXIT
   End If
   
   If IsDate(in_date_from) Then
      If Not SASDAddVar(gSASc, pSASD, "DATE_FROM", in_date_from) Then GoTo BEFORE_EXIT
   End If
   If IsDate(in_date_to) Then
      If Not SASDAddVar(gSASc, pSASD, "DATE_TO", in_date_to) Then GoTo BEFORE_EXIT
   End If
   If in_DOC_NO <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   End If
   If in_DOC_NO_LIKE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO_LIKE", in_DOC_NO_LIKE) Then GoTo BEFORE_EXIT
   End If
   If in_FLAG_COLLECT_OWER <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_COLLECT_OWNER", in_FLAG_COLLECT_OWER) Then GoTo BEFORE_EXIT
   End If
   ServiceName = "E4_RepEMSR401"
   If Not CallService(gSASc, ServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   ElseIf val(sData) > RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   out_REPAIR_REQ_DOC_NO = SASDGetValue(gSASc, rcode, "REPAIR_REQ_DOC_NO")
   out_REPAIR_REQ_STATUS = SASDGetValue(gSASc, rcode, "STATUS")
   out_doh_no = SASDGetValue(gSASc, rcode, "DOH_NO")
   out_in_repair_date = SASDGetValue(gSASc, rcode, "IN_REPAIR_DATE")
   out_OUT_REPAIR_DATE = SASDGetValue(gSASc, rcode, "OUT_REPAIR_DATE")
   out_REPAIR_TYPE_NAME = SASDGetValue(gSASc, rcode, "REPAIR_TYPE_NAME ")
   out_REPAIR_ORDER_DOC_NO = SASDGetValue(gSASc, rcode, "REPAIR_ORDER_DOC_NO")
   out_REPAIR_ORDER_STATUS = SASDGetValue(gSASc, rcode, "STATUS")
   out_REPAIR_ORDER_START_DATE = SASDGetValue(gSASc, rcode, "REPAIR_ORDER_START_DATE")
   out_REPAIR_ORDER_END_DATE = SASDGetValue(gSASc, rcode, "REPAIR_ORDER_END_DATE")
   out_SUM_PART = SASDGetValue(gSASc, rcode, "SUM_PART")
   out_SUM_MANHOUR = SASDGetValue(gSASc, rcode, "SUM_MANHOUR")
   out_SUM_PETROL = SASDGetValue(gSASc, rcode, "SUM_PETROL")
   out_SUM_PRIVATE = SASDGetValue(gSASc, rcode, "SUM_PRIVATE")
   lngRowCount = val(SASDGetValue(gSASc, rcode, ROW_COUNT))
   ReDim pData(CONST_COL_COUNT - 1) As String
   lng_REPAIR_REQ_DOC_NO = 1
   lng_REPAIR_REQ_STATUS = 1
   lng_doh_no = 1
   lng_in_repair_date = 1
   lng_OUT_REPAIR_DATE = 1
   lng_REPAIR_TYPE_NAME = 1
   lng_REPAIR_ORDER_DOC_NO = 1
   lng_REPAIR_ORDER_STATUS = 1
   lng_REPAIR_ORDER_START_DATE = 1
   lng_REPAIR_ORDER_END_DATE = 1
   lng_SUM_PART = 1
   lng_SUM_MANHOUR = 1
   lng_SUM_PETROL = 1
   lng_SUM_PRIVATE = 1

   
   ReDim dblSumToTal(CONST_SUM_PART To CONST_TOTAL) As Double
   
   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 10
   mVSP.FontBold = G_FONTBOLDDETAIL


   mVSP.TableBorder = tbNone

   For i = 1 To lngRowCount
      data_pipe = ""
      pData(CONST_NO) = i
      data_pipe = data_pipe & pData(CONST_NO) & "|"
      
      pData(CONST_REPAIR_REQ_DOC_NO) = Trim$(GetParam(out_REPAIR_REQ_DOC_NO, lng_REPAIR_REQ_DOC_NO, blnEOF))
      data_pipe = data_pipe & pData(CONST_REPAIR_REQ_DOC_NO) & "|"
      
      pData(CONST_DOH_NO) = Trim$(GetParam(out_doh_no, lng_doh_no, blnEOF))
      data_pipe = data_pipe & Format_Machine(pData(CONST_DOH_NO)) & "|"
      
      pData(CONST_IN_REPAIR_DATE) = Trim$(GetParam(out_in_repair_date, lng_in_repair_date, blnEOF))
      data_pipe = data_pipe & UserDateToThai(pData(CONST_IN_REPAIR_DATE)) & "|"
      
      pData(CONST_OUT_REPAIR_DATE) = Trim$(GetParam(out_OUT_REPAIR_DATE, lng_OUT_REPAIR_DATE, blnEOF))
      data_pipe = data_pipe & UserDateToThai(pData(CONST_OUT_REPAIR_DATE)) & "|"
      
      pData(CONST_REPAIR_TYPE_NAME) = Trim$(GetParam(out_REPAIR_TYPE_NAME, lng_REPAIR_TYPE_NAME, blnEOF))
      data_pipe = data_pipe & pData(CONST_REPAIR_TYPE_NAME) & "|"
      
      pData(CONST_REPAIR_ORDER_DOC_NO) = Trim$(GetParam(out_REPAIR_ORDER_DOC_NO, lng_REPAIR_ORDER_DOC_NO, blnEOF))
      data_pipe = data_pipe & pData(CONST_REPAIR_ORDER_DOC_NO) & "|"
      
      pData(CONST_REPAIR_ORDER_START_DATE) = Trim$(GetParam(out_REPAIR_ORDER_START_DATE, lng_REPAIR_ORDER_START_DATE, blnEOF))
      data_pipe = data_pipe & UserDateToThai(pData(CONST_REPAIR_ORDER_START_DATE)) & "|"
      
      pData(CONST_REPAIR_ORDER_END_DATE) = Trim$(GetParam(out_REPAIR_ORDER_END_DATE, lng_REPAIR_ORDER_END_DATE, blnEOF))
      data_pipe = data_pipe & UserDateToThai(pData(CONST_REPAIR_ORDER_END_DATE)) & "|"
      
      pData(CONST_SUM_PART) = Trim$(GetParam(out_SUM_PART, lng_SUM_PART, blnEOF))
      data_pipe = data_pipe & Format(val(pData(CONST_SUM_PART)), "#,##0.00") & "|"
      
      pData(CONST_SUM_MANHOUR) = Trim$(GetParam(out_SUM_MANHOUR, lng_SUM_MANHOUR, blnEOF))
      data_pipe = data_pipe & Format(val(pData(CONST_SUM_MANHOUR)), "#,##0.00") & "|"
      
      pData(CONST_SUM_PETROL) = Trim$(GetParam(out_SUM_PETROL, lng_SUM_PETROL, blnEOF))
      data_pipe = data_pipe & Format(val(pData(CONST_SUM_PETROL)), "#,##0.00") & "|"
      
      pData(CONST_SUM_PRIVATE) = Trim$(GetParam(out_SUM_PRIVATE, lng_SUM_PRIVATE, blnEOF))
      data_pipe = data_pipe & Format(val(pData(CONST_SUM_PRIVATE)), "#,##0.00") & "|"
      
      dblTotal = val(pData(CONST_SUM_PART)) + val(pData(CONST_SUM_MANHOUR)) + val(pData(CONST_SUM_PETROL)) + val(pData(CONST_SUM_PRIVATE))
      data_pipe = data_pipe & Format(dblTotal, "#,##0.00") & VSP_NEW_LINE
      Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, data_pipe, mVSP.PageHeight - (mVSP.MarginBottom + 300))
      Call mVSP.AddTable(CONST_FORMAT_TABLE_DETAIL, " ", data_pipe, mCol, , , , , , True)
      dblSumToTal(CONST_SUM_PART) = dblSumToTal(CONST_SUM_PART) + val(pData(CONST_SUM_PART))
      dblSumToTal(CONST_SUM_MANHOUR) = dblSumToTal(CONST_SUM_MANHOUR) + val(pData(CONST_SUM_MANHOUR))
      dblSumToTal(CONST_SUM_PETROL) = dblSumToTal(CONST_SUM_PETROL) + val(pData(CONST_SUM_PETROL))
      dblSumToTal(CONST_SUM_PRIVATE) = dblSumToTal(CONST_SUM_PRIVATE) + val(pData(CONST_SUM_PRIVATE))
      dblSumToTal(CONST_TOTAL) = dblSumToTal(CONST_TOTAL) + dblTotal
   Next
   data_pipe = "||||||||รวม|" & Format(dblSumToTal(CONST_SUM_PART), "#,##0.00") & "|" & Format(dblSumToTal(CONST_SUM_MANHOUR), "#,##0.00") & "|" & Format(dblSumToTal(CONST_SUM_PETROL), "#,##0.00") & "|" & Format(dblSumToTal(CONST_SUM_PRIVATE), "#,##0.00") & "|" & Format(dblSumToTal(CONST_TOTAL), "#,##0.00") & VSP_NEW_LINE
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_TOTAL, data_pipe, mVSP.PageHeight - (mVSP.MarginBottom + 300))
   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_TOTAL, 10, 14)
   Call mVSP.AddTable(CONST_FORMAT_TABLE_TOTAL, " ", data_pipe, mCol, , , , , , True)
   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_TOTAL, 10, 14)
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

Private Sub PrintHeaderReport()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String
Dim sCaption3 As String, sCaption4 As String
Dim sCaption5 As String
Dim sHeader As String


'   sCaption1 = "|" & REPORT_NAME & "|หน้าที่" & space$(2) & mVSP.CurrentPage & ";"
   sCaption1 = "|" & REPORT_NAME & "|" & VSP_NEW_LINE
   If Len(mPara("DATE_FROM")) > 0 And Len(mPara("DATE_TO")) > 0 Then
      sCaption2 = mBudgetEquipTypeDesc & "|วันที่" & space$(2) & mPara("DATE_FROM") & space$(2) & "ถึง" & space$(2) & mPara("DATE_TO") & "|วันที่พิมพ์ :" & space$(2) & Left$(mPara("DATETIME"), 16) & VSP_NEW_LINE
   Else
      sCaption2 = mBudgetEquipTypeDesc & "||วันที่พิมพ์ :" & space$(2) & Left$(mPara("DATETIME"), 16) & VSP_NEW_LINE
   End If

With mVSP
      
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP  ' 16
      .FontBold = G_FONTBOLDTOP
      .TableBorder = tbNone
     
     
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption1, mCol, , , , , , True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable
       
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption2, mCol, , , , , , True)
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

Private Function PrintTextCondition(blPrintTextCondition As Boolean) As String
On Error GoTo ErrHandle

   
   If blPrintTextCondition = False Then
      PrintTextCondition = "เงื่อนไข : "
      blPrintTextCondition = True
   Else
      PrintTextCondition = ""
   End If
   

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTextCondition")
   err.Raise gErrhandler.LastErrNo, "PrintTextCondition", gErrhandler.LastErrMsg
End Function

Private Sub PrintHeaderCondition()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String, sCaption3 As String
Dim sHeader As String
Dim sFlag As Boolean
Dim sCondition As String
Dim blPrintCondition As Boolean 'Flag Print "เงื่อนไข"
Dim sCon As String
With mVSP
   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
'
   .TableBorder = tbNone
   .FontSize = 12
   .FontName = G_FONTNAMEHEADER
   .FontBold = G_FONTBOLDHEADER
   
   sCaption1 = ""
   If Trim(mPara("ORG_FULLCODE_TO")) = "" Or Trim(mPara("ORG_FULLCODE_TO")) = gConstOrgAddressFormat Then
      sCaption1 = "ศูนย์เครื่องจักรกล|" & mPara("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mPara("ORG_NAME_FROM") & VSP_NEW_LINE
   Else
      sCaption1 = "ศูนย์เครื่องจักรกล|" & mPara("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mPara("ORG_NAME_FROM") & "  ถึง " & mPara("ORG_FULLCODE_TO") & space$(1) & ":" & space$(1) & mPara("ORG_NAME_TO") & VSP_NEW_LINE
   End If
   
   Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
   

   If mPara("DOC_NO") <> "" Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|เลขที่ พ. 6-01 : " & IIf(mPara("DOC_NO") = "%", "ทั้งหมด", mPara("DOC_NO")), mCol, , , , , , True)
   End If
   If mPara("EQ_TYPE_CODE_FROM") <> "" Then
      If mPara("EQ_TYPE_CODE_TO") <> "" Then
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักรกล : " & mPara("EQ_TYPE_CODE_FROM") & "  " & mPara("EQ_TYPE_NAME_FROM") & " ถึง " & mPara("EQ_TYPE_CODE_TO") & "  " & mPara("EQ_TYPE_NAME_TO"), mCol, , , , , , True)
      Else
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักรกล : " & mPara("EQ_TYPE_CODE_FROM") & "  " & mPara("EQ_TYPE_NAME_FROM"), mCol, , , , , , True)
      End If
   End If
   
   sCon = ""
   If mPara("FLAG_COLLECT_OWNER") <> "" Then
      sCon = PrintTextCondition(blPrintCondition) & "|" & IIf(mPara("FLAG_COLLECT_OWNER") = FLAG_Y, "เก็บเข้าต้นสังกัด", "ไม่เก็บเข้าต้นสังกัด")
      If mPara("DOH_NO") <> "" Then
         sCon = sCon & "  หมายเลขเครื่องจักรกล " & mPara("DOH_NO")
      End If
      If mPara("FLAG_CLOSE_JOB_CANCEL") <> "" Then
         sCon = sCon & "  " & IIf(mPara("FLAG_CLOSE_JOB_CANCEL") = FLAG_Y, "ปิดงานแบบยกเลิกการซ่อม", "ปิดงานไม่ยกเลิกการซ่อม")
      End If
   ElseIf mPara("DOH_NO") <> "" Then
      sCon = PrintTextCondition(blPrintCondition) & "|หมายเลขเครื่องจักรกล " & mPara("DOH_NO")
      If mPara("FLAG_CLOSE_JOB_CANCEL") <> "" Then
         sCon = sCon & "  " & IIf(mPara("FLAG_CLOSE_JOB_CANCEL") = FLAG_Y, "ปิดงานแบบยกเลิกการซ่อม", "ปิดงานไม่ยกเลิกการซ่อม")
      End If
   ElseIf mPara("FLAG_CLOSE_JOB_CANCEL") <> "" Then
      sCon = PrintTextCondition(blPrintCondition) & "|" & IIf(mPara("FLAG_CLOSE_JOB_CANCEL") = FLAG_Y, "ปิดงานแบบยกเลิกการซ่อม", "ปิดงานไม่ยกเลิกการซ่อม")
   End If
   
   Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", sCon, mCol, , , , , , True)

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
   .FontSize = 10 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
       
   .TableBorder = tbColumns
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY


'   sCaption = "ลำดับที่|เลขที่ พ.6-01|สถานะ|หมายเลขเครื่องจักร|วันที่เข้าซ่อม|วันที่ซ่อมเสร็จ|ประเภทการซ่อม|เลขที่ พ.4-05|สถานะ|วันที่เริ่มงาน|วันที่แล้วเสร็จ|ค่าอะไหล่|ค่าแรง|ค่าน้ำมัน|ค่าจ้าง|รวม;"
'   Call .AddTable(CONST_FORMAT_TABLE_HEAD, " ", sCaption, mCol, , , , , , True)
   
   sCaption = "ลำดับที่|เลขที่ พ.6-01|หมายเลข|วันที่เข้าซ่อม|วันที่ซ่อมเสร็จ|ประเภท|เลขที่ พ.4-05|วันที่เริ่มงาน|วันที่แล้วเสร็จ|ค่าอะไหล่|ค่าแรง|ค่าน้ำมัน|ค่าจ้าง|รวม" & VSP_NEW_LINE
   Call .AddTable(CONST_FORMAT_TABLE_HEAD, " ", sCaption, mCol, , , , , , True)
   sCaption = "||เครื่องจักรกล|||การซ่อม||||(บาท)|(บาท)|(บาท)|(บาท)|(บาท)" & VSP_NEW_LINE
   Call .AddTable(CONST_FORMAT_TABLE_HEAD, " ", sCaption, mCol, , , , , , True)
   
   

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
      .MarginLeft = 500 'G_MARGINLEFT
      .MarginRight = 500 'G_MARGINRIGHT

      .TableBorder = tbNone
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_FORMATPAGE")
   err.Raise gErrhandler.LastErrNo, "SET_FORMATPAGE", gErrhandler.LastErrMsg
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



