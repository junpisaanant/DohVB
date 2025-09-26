VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR502"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR502"
Private Const SCREEN_ID As String = "EMSR502"
Private Const REPORT_NAME As String = "รายงานสรุปแผนขอซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ แยกตามหน่วยงานต้นสังกัด"

Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mOverleyY As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private lngTextHeight As Long
Private Const CONST_MAX_ROW = 30
Private lngStartCurrentX As Double
Private lngStartCurrentY As Double

Private Type TypeMachine
   No As String                  'ลำดับที่
   ORG_CODE_SCODE As String        'รหัส
   ORG_NAME As String        'ชื่อ
   COUNT_PLAN As String          'จำนวนที่ขอซ่อม
   EST_REPAIR_EXPENSE As String  'ประมาณราคาค่าจ้างซ่อม
   EST_PART_EXPENSE As String    'ประมาณราคาค่าอะไหล่
   total As String               'รวม
End Type
Private mReport As TypeMachine

Private total_COUNT_PLAN As Double
Private total_EST_REPAIR_EXPENSE As Double
Private total_EST_PART_EXPENSE As Double
Private total_total As Double

Private Const CONST_COL_COUNT = 8
Private Const CONST_NO = 0             'ลำดับที่
Private Const CONST_ORG_CODE_SCODE = 1   'รหัส
Private Const CONST_ORG_NAME = 2   'ชื่อ
Private Const CONST_COUNT_PLAN = 4     'จำนวนที่ขอซ่อม
Private Const CONST_EST_REPAIR_EXPENSE = 5   'ประมาณราคาค่าจ้างซ่อม
Private Const CONST_EST_PART_EXPENSE = 6     'ประมาณราคาค่าอะไหล่
Private Const CONST_TOTAL = 7                'รวม

Private Const CONST_FORMAT_HEADER_REPORT = "<10 |^80|>10" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<35|^30|>35" & VSP_NEW_LINE

Private Const CONST_FORMAT_HEADERCON_REPORT = "<10|<17|>8|<90" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE = "^20|^25|^60|^35|^35|^35|^40" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_DETAIL = "^20|^25|<60|>35|>35|>35|>40" & VSP_NEW_LINE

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

Private Function Preview_Report(err) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData() As String
Dim i As Long

Dim in_BUDGET_YEAR As String
Dim in_ORG_CODE_SCODE_FROM As String
Dim in_ORG_CODE_SCODE_TO As String

Dim out_row_count As Long         'row count
Dim out_ORG_CODE_SCODE As String
Dim out_ORG_NAME As String
Dim out_COUNT_PLAN  As String
Dim out_EST_REPAIR_EXPENSE As String
Dim out_EST_PART_EXPENSE As String

Dim lng_ORG_CODE_SCODE As Long
Dim lng_ORG_NAME As Long
Dim lng_COUNT_PLAN As Long
Dim lng_EST_REPAIR_EXPENSE As Long
Dim lng_EST_PART_EXPENSE As Long

Dim ServiceName As String
Dim blnEOF As Boolean

   Preview_Report = False
   in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
   in_ORG_CODE_SCODE_FROM = Trim$(Replace(mPara("ORG_CODE_SCODE_FROM"), "-", ""))
   in_ORG_CODE_SCODE_TO = Trim$(Replace(mPara("ORG_CODE_SCODE_TO"), "-", ""))


   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT

   If in_ORG_CODE_SCODE_FROM <> "_____" And in_ORG_CODE_SCODE_TO <> "_____" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_SCODE_FROM", in_ORG_CODE_SCODE_FROM) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_SCODE_TO", in_ORG_CODE_SCODE_TO) Then GoTo BEFORE_EXIT
   End If
   ServiceName = "E5_RepEMSR502"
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

   out_row_count = val(SASDGetValue(gSASc, rcode, "ROW_COUNT"))
   out_ORG_CODE_SCODE = SASDGetValue(gSASc, rcode, "ORG_CODE_SCODE")
   out_ORG_NAME = SASDGetValue(gSASc, rcode, "ORG_NAME")
   out_COUNT_PLAN = SASDGetValue(gSASc, rcode, "COUNT_PLAN")
   out_EST_REPAIR_EXPENSE = SASDGetValue(gSASc, rcode, "EST_REPAIR_EXPENSE")
   out_EST_PART_EXPENSE = SASDGetValue(gSASc, rcode, "EST_PART_EXPENSE")

   ReDim pData(CONST_COL_COUNT - 1) As String
   
   lng_ORG_CODE_SCODE = 1
   lng_ORG_NAME = 1
   lng_COUNT_PLAN = 1
   lng_EST_REPAIR_EXPENSE = 1
   lng_EST_PART_EXPENSE = 1
   
   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 10
   mVSP.FontBold = G_FONTBOLDDETAIL

   For i = 1 To out_row_count
      pData(CONST_NO) = str(i)
      pData(CONST_ORG_CODE_SCODE) = GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF)
      pData(CONST_ORG_CODE_SCODE) = Format_OrgAddress(pData(CONST_ORG_CODE_SCODE), True)
      pData(CONST_ORG_NAME) = GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF)
      pData(CONST_COUNT_PLAN) = Format_Number(GetParam(out_COUNT_PLAN, lng_COUNT_PLAN, blnEOF), 0, False)
      pData(CONST_EST_REPAIR_EXPENSE) = GetParam(out_EST_REPAIR_EXPENSE, lng_EST_REPAIR_EXPENSE, blnEOF)
      pData(CONST_EST_PART_EXPENSE) = GetParam(out_EST_PART_EXPENSE, lng_EST_PART_EXPENSE, blnEOF)
      pData(CONST_TOTAL) = val(pData(CONST_EST_PART_EXPENSE)) + val(pData(CONST_EST_REPAIR_EXPENSE))
      pData(CONST_EST_REPAIR_EXPENSE) = Format_Number(pData(CONST_EST_REPAIR_EXPENSE), 2, False)
      pData(CONST_EST_PART_EXPENSE) = Format_Number(pData(CONST_EST_PART_EXPENSE), 2, False)
      pData(CONST_TOTAL) = Format_Number(pData(CONST_TOTAL), 2, False)
   
      Call GetData(pData)
      Call PrintDetail
   Next
   Call PrintTotal
   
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


   sCaption1 = "|" & REPORT_NAME & "|" & VSP_NEW_LINE
   sCaption2 = "|ประจำปีงบประมาณ" & space$(2) & mPara("BUDGET_YEAR") & "|วันที่พิมพ์ :" & space$(2) & Left$(mPara("DATETIME"), 16) & VSP_NEW_LINE
   
   

With mVSP
      
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP  ' 16
      .FontBold = G_FONTBOLDTOP
      .TableBorder = tbNone
     
     
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption1, mCol, , , , , False, True)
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

Private Sub PrintHeaderCondition()
On Error GoTo ErrHandle

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sCaption As String

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   
   .TableBorder = tbNone
'   .TableBorder = tbColumns 'for layout check
   .FontSize = 12 'G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   .FontBold = False
   
   sCaption = "เงื่อนไข :| ศูนย์เครื่องจักรกล| จาก :|" & mPara("ORG_CODE_SCODE_FROM") & "  " & mPara("ORG_NAME_FROM")
   sCaption = sCaption & "   ถึง   " & mPara("ORG_CODE_SCODE_TO") & "  " & mPara("ORG_NAME_TO")
   
Dim sCaption1 As String
Dim sCaption2 As String
   
   If Trim$(mPara("ORG_CODE_SCODE_FROM")) <> gConstOrgFormat Then
      If Len(sCaption) > 140 Then
         sCaption1 = "เงื่อนไข :| ศูนย์เครื่องจักรกล| จาก :|" & mPara("ORG_CODE_SCODE_FROM") & "  " & mPara("ORG_NAME_FROM")
         sCaption2 = "||ถึง :|" & mPara("ORG_CODE_SCODE_TO") & "  " & mPara("ORG_NAME_TO")
         Call mVSP.AddTable(CONST_FORMAT_HEADERCON_REPORT, "", sCaption1 & "||" & VSP_NEW_LINE, mCol, , , , , , True)
         Call mVSP.AddTable(CONST_FORMAT_HEADERCON_REPORT, "", sCaption2 & "||" & VSP_NEW_LINE, mCol, , , , , , True)
      Else
         Call mVSP.AddTable(CONST_FORMAT_HEADERCON_REPORT, "", sCaption & "||||" & VSP_NEW_LINE, mCol, , , , , , True)
      End If
   End If
   
'   For Show String Lengh and new Align
'   Call mVSP.AddTable(ConstConTbl, "", str$(Len(sCaption)) & "||||;", mCol, , , , , , True)
   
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

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sCaption1 As String, sCaption2 As String
   sCaption1 = "ลำดับที่|รหัสศูนย์ " & vbCrLf & "เครื่องจักรกล|ชื่อศูนย์เครื่องจักรกล|จำนวนที่ขอซ่อม (เครื่อง/คัน)|ประเมินราคาค่าซ่อม (บาท)||รวม (บาท)"
   sCaption2 = "||||ค่าจ้างซ่อม|ค่าอะไหล่|"
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   .TableBorder = tbAll
   .FontBold = False
   .FontSize = 12
   
   .StartTable
   Call .AddTable(CONST_FORMAT_TABLE, "", sCaption1, mCol, , , , , False, True)
   Call .AddTable(CONST_FORMAT_TABLE, "", sCaption2, mCol, , , , , , True)
   Call .TableCell(2, tcRowSpan, 1, 1, 2, 4)
   Call .TableCell(2, tcRowSpan, 1, 7, 2, 7)
   Call .TableCell(2, tcColSpan, 1, 5, 1, 6)
   
   'Call .TableCell("ประเมินราคาค่าซ่อม", tcText, 1, 5)
   Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 7)
   .EndTable
'*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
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
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .PaperSize = pprA4
      .Orientation = orPortrait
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

   mReport.No = pData(CONST_NO)
   mReport.ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   mReport.ORG_NAME = pData(CONST_ORG_NAME)
   mReport.COUNT_PLAN = pData(CONST_COUNT_PLAN)
   mReport.EST_REPAIR_EXPENSE = pData(CONST_EST_REPAIR_EXPENSE)
   mReport.EST_PART_EXPENSE = pData(CONST_EST_PART_EXPENSE)
   mReport.total = pData(CONST_TOTAL)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub
Private Sub PrintDetail()
On Error GoTo ErrHandle

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sDetail As String
   sDetail = mReport.No & "|" & mReport.ORG_CODE_SCODE & "|" & mReport.ORG_NAME
   sDetail = sDetail & "|" & Format_Number(mReport.COUNT_PLAN, 0, True) & "|" & Format_Number(mReport.EST_REPAIR_EXPENSE, 2, True) & "|" & Format_Number(mReport.EST_PART_EXPENSE, 2, True)
   sDetail = sDetail & "|" & Format_Number(mReport.total, 2, True)
   
   total_COUNT_PLAN = total_COUNT_PLAN + val(Format_Number((mReport.COUNT_PLAN), 2, False))
   total_EST_REPAIR_EXPENSE = total_EST_REPAIR_EXPENSE + val(Format_Number((mReport.EST_REPAIR_EXPENSE), 2, False))
   total_EST_PART_EXPENSE = total_EST_PART_EXPENSE + val(Format_Number((mReport.EST_PART_EXPENSE), 2, False))
   total_total = total_total + val(Format_Number((mReport.total), 2, False))
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************

   .FontBold = False
   .FontSize = 10
   .TableBorder = tbNone
   
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + 300))
   
   Call .AddTable(CONST_FORMAT_TABLE_DETAIL, "", sDetail, mCol, , , , , , True)
      
'*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
  
   End With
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
   sDetail = "||รวม|" & Format_Number(str(total_COUNT_PLAN), 0, True) & "|" & Format_Number(str(total_EST_REPAIR_EXPENSE), 2, True) & "|"
   sDetail = sDetail & Format_Number(str(total_EST_PART_EXPENSE), 2, True) & "|" & Format_Number(str(total_total), 2, True)
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   .FontBold = False
   .FontSize = 10
   .TableBorder = tbTopBottom
   
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + 300))
   
   Call .AddTable(CONST_FORMAT_TABLE_DETAIL, "", sDetail, mCol, , , , , , True)
   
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
