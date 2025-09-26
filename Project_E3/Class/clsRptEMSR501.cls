VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR501"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR501"
Private Const SCREEN_ID As String = "EMSR501"
Private Const REPORT_NAME As String = "รายงานสรุปแผนขอซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ แยกตามรหัสเครื่องจักร"

Implements clsReport
Private mOverleyY As Long
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private Type TypeMachine
   No As String                  'ลำดับที่
   EQ_TYPE_CODE As String        'รหัสประเภทเครื่องจักรกล
   EQ_TYPE_NAME As String        'ชื่อประเภทเครื่องจักรกล
   EQ_CAP_NAME As String         'รหัสสมรรถนะเครื่องจักรกล (ชนิด / ขนาด) : ยังไม่แน่ว่าใช่เปล่านะ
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
Private Const CONST_EQ_TYPE_CODE = 1   'รหัสประเภทเครื่องจักรกล
Private Const CONST_EQ_TYPE_NAME = 2   'ชื่อประเภทเครื่องจักรกล
Private Const CONST_EQ_CAP_NAME = 3    'รหัสสมรรถนะเครื่องจักรกล (ชนิด / ขนาด) : ยังไม่แน่ว่าใช่เปล่านะ
Private Const CONST_COUNT_PLAN = 4     'จำนวนที่ขอซ่อม
Private Const CONST_EST_REPAIR_EXPENSE = 5   'ประมาณราคาค่าจ้างซ่อม
Private Const CONST_EST_PART_EXPENSE = 6     'ประมาณราคาค่าอะไหล่
Private Const CONST_TOTAL = 7                'รวม


Private Const CONST_FORMAT_HEADER_REPORT = "<10 |<80|>10" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<30|^35|>35" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADERCON_REPORT = "<90|^5|>5" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_HEADER1 = "^7|^45       |^9|^26    |^13" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_HEADER2 = "^7|^6|^19|^20|^9|^13|^13|^13" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_DETAIL = " ^7|^6|<19|<20|>9|>13|>13|>13" & VSP_NEW_LINE


Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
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
Dim sData As String
Dim pData() As String
Dim i As Long

Dim in_BUDGET_YEAR As String
Dim IN_EQ_TYPE_CODE_FROM As String
Dim IN_EQ_TYPE_CODE_TO As String

Dim out_row_count As Long         'row count
Dim out_EQ_TYPE_CODE As String
Dim out_EQ_TYPE_NAME As String
Dim out_EQ_CAP_NAME As String
Dim out_COUNT_PLAN As String
Dim out_EST_REPAIR_EXPENSE As String
Dim out_EST_PART_EXPENSE As String

Dim lng_EQ_TYPE_CODE As Long
Dim lng_EQ_TYPE_NAME As Long
Dim lng_EQ_CAP_NAME As Long
Dim lng_COUNT_PLAN As Long
Dim lng_EST_REPAIR_EXPENSE As Long
Dim lng_EST_PART_EXPENSE As Long

Dim ServiceName As String
Dim blnEOF As Boolean

   Preview_Report = False
   in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
   IN_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
   IN_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT

   If (IN_EQ_TYPE_CODE_FROM <> "") And (IN_EQ_TYPE_CODE_TO <> "") Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_FROM", IN_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", IN_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   ServiceName = "E5_RepEMSR501"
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
   out_EQ_TYPE_CODE = SASDGetValue(gSASc, rcode, "EQ_TYPE_CODE")
   out_EQ_TYPE_NAME = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
   out_EQ_CAP_NAME = SASDGetValue(gSASc, rcode, "EQ_CAP_NAME")
   out_COUNT_PLAN = SASDGetValue(gSASc, rcode, "COUNT_PLAN")
   out_EST_REPAIR_EXPENSE = SASDGetValue(gSASc, rcode, "EST_REPAIR_EXPENSE")
   out_EST_PART_EXPENSE = SASDGetValue(gSASc, rcode, "EST_PART_EXPENSE")

   ReDim pData(CONST_COL_COUNT - 1) As String
   
   lng_EQ_TYPE_CODE = 1
   lng_EQ_TYPE_NAME = 1
   lng_EQ_CAP_NAME = 1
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
      pData(CONST_EQ_TYPE_CODE) = GetParam(out_EQ_TYPE_CODE, lng_EQ_TYPE_CODE, blnEOF)
      pData(CONST_EQ_TYPE_NAME) = GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF)
      pData(CONST_EQ_CAP_NAME) = GetParam(out_EQ_CAP_NAME, lng_EQ_CAP_NAME, blnEOF)
      pData(CONST_COUNT_PLAN) = GetParam(out_COUNT_PLAN, lng_COUNT_PLAN, blnEOF)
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
   .FontSize = 12 'G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   .FontBold = False
   
   
   sCaption = "เงื่อนไข: รหัสเครื่องจักรกลจาก : " & mPara("EQ_TYPE_CODE_FROM") & "  " & mPara("EQ_TYPE_NAME_FROM")
   sCaption = sCaption & "   ถึง   " & mPara("EQ_TYPE_CODE_TO") & "  " & mPara("EQ_TYPE_NAME_TO")
   
   
   If Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "" Then
      Call mVSP.AddTable(CONST_FORMAT_HEADERCON_REPORT, "", sCaption & "||" & VSP_NEW_LINE, mCol, , , , , , True)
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

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sCaption1 As String, sCaption2 As String
Dim startY As Double

   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   .TableBorder = tbAll
   .FontBold = False
   .FontSize = 12
   
   
   sCaption1 = "ลำดับที่|เครื่องจักรกล/ยานพาหนะ|||จำนวนที่ ขอซ่อม (เครื่อง/คัน)|ประเมินราคาค่าซ่อม (บาท)||รวม (บาท)"
   sCaption2 = "|รหัส|ประเภท|ชนิด/ขนาด||ค่าจ้างซ่อม|ค่าอะไหล่|"

   .StartTable
   Call .AddTable(CONST_FORMAT_TABLE_HEADER2, "", sCaption1, mCol, , , , , False, True)
   Call .AddTable(CONST_FORMAT_TABLE_HEADER2, "", sCaption2, mCol, , , , , , True)
   Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
   Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)
   Call .TableCell(2, tcRowSpan, 1, 8, 2, 8)
   Call .TableCell(3, tcColSpan, 1, 2)
   Call .TableCell(2, tcColSpan, 1, 6)
   Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 8)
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
   mReport.EQ_TYPE_CODE = pData(CONST_EQ_TYPE_CODE)
   mReport.EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
   mReport.EQ_CAP_NAME = pData(CONST_EQ_CAP_NAME)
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

   sDetail = mReport.No & "|" & mReport.EQ_TYPE_CODE & "|" & mReport.EQ_TYPE_NAME & "|" & mReport.EQ_CAP_NAME
   sDetail = sDetail & "|" & Format_Number(mReport.COUNT_PLAN, 0, True) & "|" & Format_Number(mReport.EST_REPAIR_EXPENSE, 2, True) & "|" & Format_Number(mReport.EST_PART_EXPENSE, 2, True)
   sDetail = sDetail & "|" & Format_Number(mReport.total, 2, True)
   
   total_COUNT_PLAN = total_COUNT_PLAN + val(Format_Number(mReport.COUNT_PLAN, 0, False))
   total_EST_REPAIR_EXPENSE = total_EST_REPAIR_EXPENSE + val(Format_Number(mReport.EST_REPAIR_EXPENSE, 2, False))
   total_EST_PART_EXPENSE = total_EST_PART_EXPENSE + val(Format_Number(mReport.EST_PART_EXPENSE, 2, False))
   total_total = total_total + val(Format_Number(mReport.total, 2, False))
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
   sDetail = "|||รวม|" & Format_Number(CStr(total_COUNT_PLAN), 0, True) & "|" & Format_Number(CStr(total_EST_REPAIR_EXPENSE), 2, True) & "|"
   sDetail = sDetail & Format_Number(CStr(total_EST_PART_EXPENSE), 2, True) & "|" & Format_Number(CStr(total_total), 2, True)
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
