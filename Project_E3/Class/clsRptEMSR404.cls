VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR404"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR404"
Private Const REPORT_NAME As String = "รายงานสรุปการจ้างซ่อมเอกชน"
Private Const SCREEN_ID As String = "EMS404"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mBudgetEquipTypeDesc As String
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private Const CONST_FORMAT_HEADER1 = "^5|^8|^6|^8|^8|^15|^8|^42" & VSP_NEW_LINE ' 8 cols
Private Const CONST_FORMAT_HEADER2 = "^5|^8|^6|^8|^8|^15|^8|^10|^10|^10|^12" & VSP_NEW_LINE '11 cols
Private Const CONST_FORMAT_DETAIL = " ^5|<8|^6|<8|<8|<15|>8|>10|>10|>10|>12" & VSP_NEW_LINE '11 cols
Private Const CONST_FORMAT_TOTAL = "  >5|<8|^6|<8|<8|>15|>8|>10|>10|>10|>12" & VSP_NEW_LINE '11 cols
Private Const CONST_FORMAT_HEADER_REPORT = "<30|^35|>35" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT = "<10|<90" & VSP_NEW_LINE
Private lngStartCurrentX As Double
Private lngStartCurrentY As Double
Private Const CONST_COL_COUNT = 12
Private Const CONST_NO = 0             'ลำดับที่
Private Const CONST_TYPE = 1 'ประเภทการจ้าง L: บริการหล่อลื่น M: ซ่อมบำรุง O: ซ่อมใหญ่
Private Const CONST_START_DATE = 2 'วันที่เริ่มงาน
Private Const CONST_SERVICE_DOC_NO = 3 'เลขที่ใบจ้างบริการ
Private Const CONST_SERVICE_STATUS = 4
Private Const CONST_DOH_NO = 5 'หมายเลขเครื่องจักรกล
Private Const CONST_COMPANY_NAME = 6 'ชื่อบริษัท
Private Const CONST_SUM_PART = 7 'ค่าวัสดุที่ส่งไปกับค่าจักร
Private Const CONST_SERVICE_SUM_PART = 8 'ส่วนเอกชน - ค่าวัสดุ
Private Const CONST_SERVICE_SUM_MANHOUR = 9 'ส่วนเอกชน - ค่าแรง
Private Const CONST_SERVICE_SUM_OTHER = 10 'ส่วนเอกชน - ค่าอื่น
Private Const CONST_TOTAL = 11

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
Dim data_pipe As String

Dim in_BUDGET_EQUIP_TYPE As String
Dim in_ORG_FULLCODE_FROM As String
Dim in_ORG_FULLCODE_TO As String
Dim in_date_from As String
Dim in_date_to As String
Dim in_SERVICE_PRIVATE_TYPE As String
Dim in_DOH_NO As String
Dim in_COMPANY_NAME As String
Dim in_COMPANY_NAME_LIKE As String
Dim IN_EQ_TYPE_CODE_FROM As String
Dim IN_EQ_TYPE_CODE_TO As String

Dim out_TYPE As String
Dim out_START_DATE As String
Dim out_SERVICE_DOC_NO As String
Dim out_SERVICE_STATUS As String
Dim out_doh_no As String
Dim out_COMPANY_NAME As String
Dim out_SUM_PART As String
Dim out_SERVICE_SUM_PART As String
Dim out_SERVICE_SUM_MANHOUR As String
Dim out_SERVICE_SUM_OTHER As String


Dim lng_TYPE As Long
Dim lng_START_DATE As Long
Dim lng_SERVICE_DOC_NO As Long
Dim lng_SERVICE_STATUS As Long
Dim lng_doh_no As Long
Dim lng_COMPANY_NAME As Long
Dim lng_SUM_PART As Long
Dim lng_SERVICE_SUM_PART As Long
Dim lng_SERVICE_SUM_MANHOUR As Long
Dim lng_SERVICE_SUM_OTHER As Long

Dim dblTotal As Double
Dim dblSumToTal() As Double

Dim ServiceName As String
Dim blnEOF As Boolean


   Preview_Report = False

   in_BUDGET_EQUIP_TYPE = Trim$(mPara("BUDGET_EQUIP_TYPE"))
   in_ORG_FULLCODE_FROM = Trim$(mPara("ORG_FULLCODE_FROM"))
   in_ORG_FULLCODE_TO = Trim$(mPara("ORG_FULLCODE_TO"))
   in_date_from = Trim$(mPara("DATE_FROM"))
   in_date_to = Trim$(mPara("DATE_TO"))
   in_SERVICE_PRIVATE_TYPE = Trim$(mPara("SERVICE_PRIVATE_TYPE"))
   in_COMPANY_NAME = Trim$(mPara("COMPANY_NAME"))
   in_COMPANY_NAME_LIKE = Trim$(mPara("COMPANY_NAME_LIKE"))
   in_DOH_NO = Trim$(mPara("DOH_NO"))
   IN_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
   IN_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
   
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
   If IsDate(in_date_from) Then
      If Not SASDAddVar(gSASc, pSASD, "DATE_FROM", DateDMY2YMD(in_date_from)) Then GoTo BEFORE_EXIT
   End If
   If IsDate(in_date_to) Then
      If Not SASDAddVar(gSASc, pSASD, "DATE_TO", DateDMY2YMD(in_date_to)) Then GoTo BEFORE_EXIT
   End If
   If in_SERVICE_PRIVATE_TYPE <> "" Then
      If Trim$(in_SERVICE_PRIVATE_TYPE) <> FLAG_FOR_JOB_ALL_FLAG Then
         If Not SASDAddVar(gSASc, pSASD, "SERVICE_PRIVATE_TYPE", in_SERVICE_PRIVATE_TYPE) Then GoTo BEFORE_EXIT
      End If
   End If
   If in_COMPANY_NAME <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "COMPANY_NAME", in_COMPANY_NAME) Then GoTo BEFORE_EXIT
   End If
   If in_COMPANY_NAME_LIKE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "COMPANY_NAME_LIKE", in_COMPANY_NAME_LIKE) Then GoTo BEFORE_EXIT
   End If
   If in_DOH_NO <> "" And Trim(mPara("DOH_NO")) <> gConstMachineFormat9 And Trim(mPara("DOH_NO")) <> gConstMachineFormat8 Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", in_DOH_NO) Then GoTo BEFORE_EXIT
   End If
  
   ServiceName = "E4_RepEMSR404"
   If Not CallService(gSASc, ServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   ElseIf val(sData) > RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   out_TYPE = SASDGetValue(gSASc, rcode, "TYPE")
   out_START_DATE = SASDGetValue(gSASc, rcode, "START_DATE")
   out_SERVICE_DOC_NO = SASDGetValue(gSASc, rcode, "SERVICE_DOC_NO")
   out_SERVICE_STATUS = SASDGetValue(gSASc, rcode, "STATUS")
   out_doh_no = SASDGetValue(gSASc, rcode, "DOH_NO")
   out_COMPANY_NAME = SASDGetValue(gSASc, rcode, "COMPANY_NAME")
   out_SUM_PART = SASDGetValue(gSASc, rcode, "SUM_PART")
   out_SERVICE_SUM_PART = SASDGetValue(gSASc, rcode, "SERVICE_SUM_PART")
   out_SERVICE_SUM_MANHOUR = SASDGetValue(gSASc, rcode, "SERVICE_SUM_REPAIR")
   out_SERVICE_SUM_OTHER = SASDGetValue(gSASc, rcode, "OTHER_PRICE")

   lngRowCount = val(SASDGetValue(gSASc, rcode, ROW_COUNT))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   lng_TYPE = 1
   lng_START_DATE = 1
   lng_SERVICE_DOC_NO = 1
   lng_SERVICE_STATUS = 1
   lng_doh_no = 1
   lng_COMPANY_NAME = 1
   lng_SUM_PART = 1
   lng_SERVICE_SUM_PART = 1
   lng_SERVICE_SUM_MANHOUR = 1
   lng_SERVICE_SUM_OTHER = 1
   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 10
   mVSP.FontBold = G_FONTBOLDDETAIL
   mVSP.TableBorder = tbNone
   ReDim dblSumToTal(CONST_SUM_PART To CONST_TOTAL) As Double
   For i = 1 To lngRowCount
      data_pipe = ""
      pData(CONST_NO) = i
      data_pipe = pData(CONST_NO) & "|"

      pData(CONST_TYPE) = Trim$(GetParam(out_TYPE, lng_TYPE, blnEOF))
      data_pipe = data_pipe & GetFlagForJobDesc(pData(CONST_TYPE)) & "|"
      
      pData(CONST_START_DATE) = Trim$(GetParam(out_START_DATE, lng_START_DATE, blnEOF))
      data_pipe = data_pipe & UserDateToThai(pData(CONST_START_DATE)) & "|"
      
      pData(CONST_SERVICE_DOC_NO) = Trim$(GetParam(out_SERVICE_DOC_NO, lng_SERVICE_DOC_NO, blnEOF))
      data_pipe = data_pipe & pData(CONST_SERVICE_DOC_NO) & "|"
      
      pData(CONST_DOH_NO) = Trim$(GetParam(out_doh_no, lng_doh_no, blnEOF))
      If pData(CONST_DOH_NO) = "" Then
         data_pipe = data_pipe & "|"
      Else
         data_pipe = data_pipe & Format_Machine(pData(CONST_DOH_NO)) & "|"
      End If
      
      pData(CONST_COMPANY_NAME) = Trim$(GetParam(out_COMPANY_NAME, lng_COMPANY_NAME, blnEOF))
      data_pipe = data_pipe & pData(CONST_COMPANY_NAME) & "|"
      
      pData(CONST_SUM_PART) = Trim$(GetParam(out_SUM_PART, lng_SUM_PART, blnEOF))
      data_pipe = data_pipe & Format(val(pData(CONST_SUM_PART)), "#,##0.00") & "|"
      
      pData(CONST_SERVICE_SUM_PART) = Trim$(GetParam(out_SERVICE_SUM_PART, lng_SERVICE_SUM_PART, blnEOF))
      data_pipe = data_pipe & Format(val(pData(CONST_SERVICE_SUM_PART)), "#,##0.00") & "|"
      pData(CONST_SERVICE_SUM_MANHOUR) = Trim$(GetParam(out_SERVICE_SUM_MANHOUR, lng_SERVICE_SUM_MANHOUR, blnEOF))
      data_pipe = data_pipe & Format(val(pData(CONST_SERVICE_SUM_MANHOUR)), "#,##0.00") & "|"
      pData(CONST_SERVICE_SUM_OTHER) = Trim$(GetParam(out_SERVICE_SUM_OTHER, lng_SERVICE_SUM_OTHER, blnEOF))
      data_pipe = data_pipe & Format(val(pData(CONST_SERVICE_SUM_OTHER)), "#,##0.00") & "|"
      dblTotal = val(pData(CONST_SUM_PART)) + val(pData(CONST_SERVICE_SUM_PART)) + val(pData(CONST_SERVICE_SUM_MANHOUR)) + val(pData(CONST_SERVICE_SUM_OTHER))
      data_pipe = data_pipe & Format(val(dblTotal), "#,##0.00") & VSP_NEW_LINE
      Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL, data_pipe, mVSP.PageHeight - (mVSP.MarginBottom + 300))
      Call mVSP.AddTable(CONST_FORMAT_DETAIL, " ", data_pipe, mCol, , , , , , True)
      dblSumToTal(CONST_SERVICE_SUM_PART) = dblSumToTal(CONST_SERVICE_SUM_PART) + val(pData(CONST_SERVICE_SUM_PART))
      dblSumToTal(CONST_SERVICE_SUM_MANHOUR) = dblSumToTal(CONST_SERVICE_SUM_MANHOUR) + val(pData(CONST_SERVICE_SUM_MANHOUR))
      dblSumToTal(CONST_SERVICE_SUM_OTHER) = dblSumToTal(CONST_SERVICE_SUM_OTHER) + val(pData(CONST_SERVICE_SUM_OTHER))
      dblSumToTal(CONST_TOTAL) = dblSumToTal(CONST_TOTAL) + dblTotal
  
   Next
   data_pipe = "|||||รวม|" & Format(dblSumToTal(CONST_SUM_PART), "#,##0.00") & "|" & Format(dblSumToTal(CONST_SERVICE_SUM_PART), "#,##0.00") & "|" & Format(dblSumToTal(CONST_SERVICE_SUM_MANHOUR), "#,##0.00") & "|" & Format(dblSumToTal(CONST_SERVICE_SUM_OTHER), "#,##0.00") & "|" & Format(dblSumToTal(CONST_TOTAL), "#,##0.00") & VSP_NEW_LINE
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TOTAL, data_pipe, mVSP.PageHeight - (mVSP.MarginBottom + 300))
   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TOTAL, 7, 11)
   Call mVSP.AddTable(CONST_FORMAT_TOTAL, " ", data_pipe, mCol, , , , , , True)
   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TOTAL, 7, 11)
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

Dim blPrintCondition As Boolean 'Flag Print "เงื่อนไข"
Dim sCondition As String

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
'
   .TableBorder = tbNone
   .FontSize = 12 'G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   .FontBold = G_FONTBOLDHEADER
   
   sCaption1 = ""
   If Trim(mPara("ORG_FULLCODE_TO")) = "" Or Trim(mPara("ORG_FULLCODE_TO")) = gConstOrgAddressFormat Then
      sCaption1 = "ศูนย์เครื่องจักรกล|" & mPara("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mPara("ORG_NAME_FROM") & VSP_NEW_LINE
   Else
      sCaption1 = "ศูนย์เครื่องจักรกล|" & mPara("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mPara("ORG_NAME_FROM") & "  ถึง " & mPara("ORG_FULLCODE_TO") & space$(1) & ":" & space$(1) & mPara("ORG_NAME_TO") & VSP_NEW_LINE
   End If
     
   Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
   If mPara("EQ_TYPE_CODE_FROM") <> "" Then
      If mPara("EQ_TYPE_CODE_TO") <> "" Then
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักรกล : " & mPara("EQ_TYPE_CODE_FROM") & "  " & mPara("EQ_TYPE_NAME_FROM") & " ถึง " & mPara("EQ_TYPE_CODE_TO") & "  " & mPara("EQ_TYPE_NAME_TO"), mCol, , , , , , True)
      Else
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักรกล : " & mPara("EQ_TYPE_CODE_FROM") & "  " & mPara("EQ_TYPE_NAME_FROM"), mCol, , , , , , True)
      End If
   End If
   If mPara("DOH_NO") <> "" Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|หมายเลขเครื่องจักรกล : " & mPara("DOH_NO"), mCol, , , , , , True)
   End If
   If mPara("SERVICE_PRIVATE_TYPE") <> "" Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|ประเภทการจ้าง : " & GetFlagForJobDesc(mPara("SERVICE_PRIVATE_TYPE")), mCol, , , , , , True)
   End If
   If mPara("COMPANY_NAME") <> "" Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|เอกชนผู้ซ่อม : " & mPara("COMPANY_NAME"), mCol, , , , , , True)
   End If
   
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
   sCaption = "ลำดับ|ประเภท|วันที่เริ่มงาน|เลขที่ EA2|หมายเลข|เอกชนผู้ซ่อม|ค่าวัสดุที่ส่งไป|ส่วนเอกชน" & VSP_NEW_LINE
   Call .AddTable(CONST_FORMAT_HEADER1, " ", sCaption, mCol, , , , , , True)
   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_HEADER1, 8, 8)
   sCaption = "ที่|การจ้าง|||เครื่องจักร||กับเครื่องจักร|ค่าวัสดุ|ค่าแรง|ค่าอื่นๆ|รวม" & VSP_NEW_LINE
   Call .AddTable(CONST_FORMAT_HEADER2, " ", sCaption, mCol, , , , , , True)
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


