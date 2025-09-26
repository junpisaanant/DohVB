VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR406"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSR406"
Private Const REPORT_NAME As String = "รายงานสรุปความก้าวหน้าของการซ่อมเครื่องจักรกล/อุปกรณ์ประจำวัน"
Private Const SCREEN_ID As String = "EMSR406"

Private mBudgetEquipTypeDesc As String

Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long

Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean

Private Const CONST_FORMAT_HEAD1 = " ^10|^11|^57    |^22" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEAD2 = " ^10|^11|^12|^45|^22" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "^10|^11|^12|<45|>22" & VSP_NEW_LINE
Private Const CONST_FORMAT_TOTAL = " >10|^11|^12|>45|>22" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT = "<12|^76|>12" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<33|^34|>33" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT = "<13|<87" & VSP_NEW_LINE

Private lngStartCurrentX As Double
Private lngStartCurrentY As Double

Private Const CONST_COL_COUNT = 6
Private Const CONST_NO = 0             'ลำดับที่
Private Const CONST_PROG_REPORT_ID = 1 'ประเภทเงิน 'F' : ในเงินทุน'B' : นอกเงินทุน
Private Const CONST_REPORT_DATE = 2 ' รหัสหน่วยงาน
Private Const CONST_PROG_REPAIR_CODE = 3 '   วันที่ใบรายงานความก้าวหน้า จาก
Private Const CONST_PROG_REPAIR_NAME = 4 '  วันที่ใบรายงานความก้าวหน้า ถึง
Private Const CONST_EQUIP_AMOUNT = 5 '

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
Dim in_ORG_FULLCODE_FROM As String
Dim in_ORG_FULLCODE_TO As String
Dim in_date_from As String
Dim in_date_to As String
Dim out_report_Date As String
Dim out_PROG_REPAIR_CODE As String
Dim out_PROG_REPAIR_NAME As String
Dim out_EQUIP_AMOUNT As String
Dim lng_report_Date As Long
Dim lng_PROG_REPAIR_CODE As Long
Dim lng_PROG_REPAIR_NAME As Long
Dim lng_EQUIP_AMOUNT As Long
Dim ServiceName As String
Dim blnEOF As Boolean
Dim dblTotal As Double
Dim sPreviousDate As String
Dim row As Long
   Preview_Report = False
   in_BUDGET_EQUIP_TYPE = Trim$(mPara("BUDGET_EQUIP_TYPE"))
   in_ORG_FULLCODE_FROM = Trim$(mPara("ORG_FULLCODE_FROM"))
   in_ORG_FULLCODE_TO = Trim$(mPara("ORG_FULLCODE_TO"))
   in_date_from = Trim$(mPara("DATE_FROM"))
   in_date_to = Trim$(mPara("DATE_TO"))

   in_ORG_FULLCODE_FROM = Replace(in_ORG_FULLCODE_FROM, "-", "")
   in_ORG_FULLCODE_TO = Replace(in_ORG_FULLCODE_TO, "-", "")

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT

   If IsDate(in_date_from) Then
      If Not SASDAddVar(gSASc, pSASD, "DATE_FROM", DateDMY2YMD(in_date_from)) Then GoTo BEFORE_EXIT
   End If
   If IsDate(in_date_to) Then
      If Not SASDAddVar(gSASc, pSASD, "DATE_TO", DateDMY2YMD(in_date_to)) Then GoTo BEFORE_EXIT
   End If
   If in_ORG_FULLCODE_FROM <> "" And Trim$(mPara("ORG_FULLCODE_FROM")) <> gConstOrgAddressFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_FROM", in_ORG_FULLCODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If in_ORG_FULLCODE_TO <> "" And Trim$(mPara("ORG_FULLCODE_TO")) <> gConstOrgAddressFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_TO", in_ORG_FULLCODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   ServiceName = "E4_RepEMSR406"
   If Not CallService(gSASc, ServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   ElseIf val(sData) > RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   out_report_Date = SASDGetValue(gSASc, rcode, "REPORT_DATE")
   out_PROG_REPAIR_CODE = SASDGetValue(gSASc, rcode, "PROG_REPAIR_CODE")
   out_PROG_REPAIR_NAME = SASDGetValue(gSASc, rcode, "PROG_REPAIR_NAME")
   out_EQUIP_AMOUNT = SASDGetValue(gSASc, rcode, "EQUIP_AMOUNT")


   lngRowCount = val(SASDGetValue(gSASc, rcode, ROW_COUNT))
   ReDim pData(CONST_COL_COUNT - 1) As String


   lng_report_Date = 1
   lng_PROG_REPAIR_CODE = 1
   lng_PROG_REPAIR_NAME = 1
   lng_EQUIP_AMOUNT = 1

   
   
   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 12
   mVSP.FontBold = G_FONTBOLDDETAIL

   mVSP.TableBorder = tbNone
   
   row = 1

   For i = 1 To lngRowCount
      data_pipe = ""
      
      
      pData(CONST_NO) = row
      pData(CONST_REPORT_DATE) = Trim$(GetParam(out_report_Date, lng_report_Date, blnEOF))
      pData(CONST_PROG_REPAIR_CODE) = Trim$(GetParam(out_PROG_REPAIR_CODE, lng_PROG_REPAIR_CODE, blnEOF))
      pData(CONST_PROG_REPAIR_NAME) = Trim$(GetParam(out_PROG_REPAIR_NAME, lng_PROG_REPAIR_NAME, blnEOF))
      pData(CONST_EQUIP_AMOUNT) = Trim$(GetParam(out_EQUIP_AMOUNT, lng_EQUIP_AMOUNT, blnEOF))
   
      
      
      
      
      
      
      If i = 1 Then
         data_pipe = pData(CONST_NO) & "|"
         data_pipe = data_pipe & UserDateToThai(pData(CONST_REPORT_DATE)) & "|"
         data_pipe = data_pipe & pData(CONST_PROG_REPAIR_CODE) & "|"
         data_pipe = data_pipe & pData(CONST_PROG_REPAIR_NAME) & "|"
         data_pipe = data_pipe & Format(pData(CONST_EQUIP_AMOUNT), "#,##0") & VSP_NEW_LINE
      Else
         If sPreviousDate = pData(CONST_REPORT_DATE) Then
            data_pipe = "|"
            data_pipe = data_pipe & "|"
            data_pipe = data_pipe & pData(CONST_PROG_REPAIR_CODE) & "|"
            data_pipe = data_pipe & pData(CONST_PROG_REPAIR_NAME) & "|"
            data_pipe = data_pipe & Format(pData(CONST_EQUIP_AMOUNT), "#,##0") & VSP_NEW_LINE
         Else
         
            data_pipe = "|||รวม|" & Format(dblTotal, "#,##0") & VSP_NEW_LINE
            Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TOTAL, data_pipe, mVSP.PageHeight - (mVSP.MarginBottom + 300))
            
            Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TOTAL, 5, 5)
            Call mVSP.AddTable(CONST_FORMAT_TOTAL, " ", data_pipe, mCol, , , , , , True)
            Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TOTAL, 1, 5)
            
            dblTotal = 0
            
            row = row + 1
            
            data_pipe = row & "|"
            data_pipe = data_pipe & UserDateToThai(pData(CONST_REPORT_DATE)) & "|"
            data_pipe = data_pipe & pData(CONST_PROG_REPAIR_CODE) & "|"
            data_pipe = data_pipe & pData(CONST_PROG_REPAIR_NAME) & "|"
            data_pipe = data_pipe & Format(pData(CONST_EQUIP_AMOUNT), "#,##0") & VSP_NEW_LINE
            
            
         End If
      End If
      
      Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL, data_pipe, mVSP.PageHeight - (mVSP.MarginBottom + 300))
      Call mVSP.AddTable(CONST_FORMAT_DETAIL, " ", data_pipe, mCol, , , , , , True)
   
      sPreviousDate = pData(CONST_REPORT_DATE)
      
      dblTotal = dblTotal + val(pData(CONST_EQUIP_AMOUNT))
      
 
   Next
   
   data_pipe = "|||รวม|" & Format(dblTotal, "#,##0") & VSP_NEW_LINE
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TOTAL, data_pipe, mVSP.PageHeight - (mVSP.MarginBottom + 300))
   
   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TOTAL, 5, 5)
   Call mVSP.AddTable(CONST_FORMAT_TOTAL, " ", data_pipe, mCol, , , , , , True)
   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TOTAL, 1, 5)
   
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
   
Dim sCon1 As String
Dim sCon2 As String
Dim constTbl As String

constTbl = "<13|>5|<82" & VSP_NEW_LINE

   If Trim(mPara("ORG_FULLCODE_TO")) = "" Or Trim(mPara("ORG_FULLCODE_TO")) = gConstOrgAddressFormat Then
      sCaption1 = "ศูนย์เครื่องจักรกล |" & mPara("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mPara("ORG_NAME_FROM") & VSP_NEW_LINE
      Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
   Else
      sCaption1 = "ศูนย์เครื่องจักรกล |จาก|" & mPara("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mPara("ORG_NAME_FROM") & "  ถึง " & mPara("ORG_FULLCODE_TO") & space$(1) & ":" & space$(1) & mPara("ORG_NAME_TO") & VSP_NEW_LINE
      If Len(sCaption1) > 115 Then
      'เกิน ก็แบ่ง
         sCon1 = "ศูนย์เครื่องจักรกล |จาก|" & mPara("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mPara("ORG_NAME_FROM")
         sCon2 = "|ถึง|" & mPara("ORG_FULLCODE_TO") & space$(1) & ":" & space$(1) & mPara("ORG_NAME_TO") & VSP_NEW_LINE
         Call .AddTable(constTbl, "", sCon1, mCol, , , , , , True)
         Call .AddTable(constTbl, "", sCon2, mCol, , , , , , True)
      Else
      'ไม่เกินก็จัดลงทั้งอย่างงั้น
         Call .AddTable(constTbl, "", sCaption1, mCol, , , , , , True)
      End If
   End If
'   sCaption1 = sCaption1 & str$(Len(sCaption1))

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


   sCaption = "ลำดับที่|วันที่รายงาน|ความก้าวหน้าของการซ่อม|จำนวนใบรายงานขอซ่อมฯ" & VSP_NEW_LINE
   Call .AddTable(CONST_FORMAT_HEAD1, " ", sCaption, mCol, , , , , , True)
   
   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_HEAD1, 3, 3)
   
   sCaption = "||รหัส|รายละเอียด||" & VSP_NEW_LINE
   Call .AddTable(CONST_FORMAT_HEAD2, " ", sCaption, mCol, , , , , , True)
   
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



