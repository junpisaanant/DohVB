VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR508"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR508"
Private Const SCREEN_ID As String = "EMSR508"
Private Const REPORT_NAME As String = "รายงานสรุปจำนวนความคืบหน้าการซ่อมปรับปรุงสภาพ"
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
   No As String                  'ลำดับที่
   ORG_CODE_SCODE As String
   ORG_NAME As String
   COUNT_PLAN As String
   BUDGET_REPAIR As String
   BUDGET_PART As String
   COUNT_REPAIR As String
   REPAIR_EXPENSE As String
   PART_EXPENSE As String
   BUDGET_APPROVE As String
   ALL_EXPENSE As String
   COUNT_NOTREPAIR As String
   BUDGET_REMAIN As String
   ORG_CODE_REPAIR As String
End Type

Private mReport() As TypeMachine

Private total_BUDGET_APPROVE As Double
Private total_ALL_EXPENSE As Double
Private total_BUDGET_REMAIN As Double
Private total_COUNT_PLAN As Double
Private total_COUNT_REPAIR As Double
Private total_COUNT_NOTREPAIR As Double

Private Const CONST_COL_COUNT = 14
Private Const CONST_NO = 0             'ลำดับที่
Private Const CONST_ORG_CODE_SCODE = 1   '
Private Const CONST_ORG_NAME = 2  '
Private Const CONST_COUNT_PLAN = 3    '
Private Const CONST_BUDGET_REPAIR = 4     '
Private Const CONST_BUDGET_PART = 5   '
Private Const CONST_COUNT_REPAIR = 6     '
Private Const CONST_REPAIR_EXPENSE = 7                '
Private Const CONST_PART_EXPENSE = 8     '
Private Const CONST_BUDGET_APPROVE = 9   '
Private Const CONST_ALL_EXPENSE = 10
Private Const CONST_COUNT_NOTREPAIR = 11
Private Const CONST_BUDGET_REMAIN = 12
Private Const CONST_ORG_CODE_REPAIR = 13

Private Const CONST_FORMAT_CONDITION_REPORT = "<7|<93" & VSP_NEW_LINE

Private Const CONST_FORMAT_HEADER_REPORT = "<20|^60|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE = "^6|^22|^14|^12|^12|^10|^14|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_DETAIL = "^6|<22|^14|>12|^12|>10|^14|>10" & VSP_NEW_LINE

Private Const CONST_FORMAT_HEADER_REPORT1 = "<10 |^80|>10" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADERCON_REPORT = "<90|^5|>5" & VSP_NEW_LINE

Private lngTextHeight As Long
Private Const CONST_MAX_ROW = 30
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
Dim lngRowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long

Dim in_PLAN_OWNER_ORG As String
Dim in_BUDGET_YEAR As String
Dim in_ORG_CODE_SCODE_FROM As String
Dim in_ORG_CODE_SCODE_TO As String
    
Dim out_ORG_CODE_SCODE As String
Dim out_ORG_NAME As String
Dim out_COUNT_PLAN  As String
Dim out_BUDGET_REPAIR As String
Dim out_BUDGET_PART As String
Dim out_COUNT_REPAIR As String
Dim out_REPAIR_EXPENSE As String
Dim out_PART_EXPENSE As String
Dim out_BUDGET_APPROVE As String
Dim out_ALL_EXPENSE As String
Dim out_COUNT_NOTREPAIR As String
Dim out_BUDGET_REMAIN As String
Dim out_ORG_CODE_REPAIR As String

Dim lng_ORG_CODE_SCODE As Long
Dim lng_ORG_NAME As Long
Dim lng_COUNT_PLAN As Long
Dim lng_BUDGET_REPAIR As Long
Dim lng_BUDGET_PART As Long
Dim lng_COUNT_REPAIR As Long
Dim lng_REPAIR_EXPENSE As Long
Dim lng_BUDGET_APPROVE As Long
Dim lng_ALL_EXPENSE As Long
Dim lng_COUNT_NOTREPAIR As Long
Dim lng_BUDGET_REMAIN As Long
Dim lng_PART_EXPENSE As Long
Dim lng_ORG_CODE_REPAIR As Long

Dim serviceName As String
Dim blnEOF As Boolean

   Preview_Report = False
   in_PLAN_OWNER_ORG = "2"
   in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
   in_ORG_CODE_SCODE_FROM = Trim$(Replace(mPara("ORG_CODE_SCODE_FROM"), "-", ""))
   in_ORG_CODE_SCODE_TO = Trim$(Replace(mPara("ORG_CODE_SCODE_TO"), "-", ""))

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PLAN_OWNER_ORG", in_PLAN_OWNER_ORG) Then GoTo BEFORE_EXIT
   
   If in_ORG_CODE_SCODE_FROM <> "_____" And in_ORG_CODE_SCODE_TO <> "_____" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_SCODE_FROM", in_ORG_CODE_SCODE_FROM) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_SCODE_TO", in_ORG_CODE_SCODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   serviceName = "E5_RepEMSR507"
   If Not CallService(gSASc, serviceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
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
   out_COUNT_PLAN = SASDGetValue(gSASc, rcode, "COUNT_PLAN")
   out_BUDGET_REPAIR = SASDGetValue(gSASc, rcode, "BUDGET_REPAIR")
   out_BUDGET_PART = SASDGetValue(gSASc, rcode, "BUDGET_PART")
   out_COUNT_REPAIR = SASDGetValue(gSASc, rcode, "COUNT_REPAIR")
   out_REPAIR_EXPENSE = SASDGetValue(gSASc, rcode, "REPAIR_EXPENSE")
   out_PART_EXPENSE = SASDGetValue(gSASc, rcode, "PART_EXPENSE")
   'out_ORG_CODE_REPAIR = SASDGetValue(gSASc, rcode, "ORG_CODE_REPAIR")
 '### TEST ###
'   out_ORG_CODE_SCODE = "52000|52000|52000|52000|52000|53000|53000|53000|53000|53000|53300|53300|53300|53300|53300|53300|53300|53300|53300|53300|53300|53300|53300|53300|53300|53300|53300|53300|"
'   out_ORG_NAME = "แขวงทางการน่านที่(2)|สำนักทางหลวงที่1(เชียงใหม่)|ชม.|ชม.|ชม.|น่าน|น่าน|น่าน|น่าน|น่าน|ชร.|ชร.|ชร.|ชร.|ชร.|ชร.|ชร.|ชร.|ชร.|ชร.|ชร.|ชร.|ชร.|ชร.|ชร.|ชร.|ชร.|ชร.|"
'   out_COUNT_PLAN = "5|6|3|5|3|6|4|32|2|4|5|4|6|7|4|5|4|6|7|4|5|4|6|7|4|"
'   out_BUDGET_REPAIR = "8|9|0|8|8|76|55|85|48|4|84|8|54|8|99|84|8|54|8|99|84|8|54|8|99|"
'   out_BUDGET_PART = "0|8|76|5|7|85|8|43|8|437|8|43|3|784|3|8|43|3|784|3|8|43|3|784|3|"
'   out_COUNT_REPAIR = "1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|"
'   out_REPAIR_EXPENSE = "1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|"
'   out_PART_EXPENSE = "1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|"
 '### TEST ###
   lngRowCount = val(SASDGetValue(gSASc, rcode, ROW_COUNT))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim mReport(1) As TypeMachine

   lng_ORG_CODE_SCODE = 1
   lng_ORG_NAME = 1
   lng_COUNT_PLAN = 1
   lng_BUDGET_REPAIR = 1
   lng_BUDGET_PART = 1
   lng_COUNT_REPAIR = 1
   lng_REPAIR_EXPENSE = 1
   lng_PART_EXPENSE = 1
   lng_BUDGET_APPROVE = 1
   lng_ALL_EXPENSE = 1
   lng_COUNT_NOTREPAIR = 1
   lng_BUDGET_REMAIN = 1
  ' lng_ORG_CODE_REPAIR = 1

   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.fontSize = 10
   mVSP.fontBold = G_FONTBOLDDETAIL

   For i = 1 To lngRowCount
      pData(CONST_NO) = i
      pData(CONST_ORG_CODE_SCODE) = Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF))
      pData(CONST_ORG_CODE_SCODE) = IIf(pData(CONST_ORG_CODE_SCODE) <> "", Format_OrgAddress(pData(CONST_ORG_CODE_SCODE), True), pData(CONST_ORG_CODE_SCODE))
      pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(CONST_COUNT_PLAN) = Format_Number(GetParam(out_COUNT_PLAN, lng_COUNT_PLAN, blnEOF), 0, False)
      pData(CONST_BUDGET_REPAIR) = Format_Number(GetParam(out_BUDGET_REPAIR, lng_BUDGET_REPAIR, blnEOF), 2, False)
      pData(CONST_BUDGET_PART) = Format_Number(GetParam(out_BUDGET_PART, lng_BUDGET_PART, blnEOF), 2, False)
      pData(CONST_COUNT_REPAIR) = Format_Number(GetParam(out_COUNT_REPAIR, lng_COUNT_REPAIR, blnEOF), 0, False)
      pData(CONST_REPAIR_EXPENSE) = Format_Number(GetParam(out_REPAIR_EXPENSE, lng_REPAIR_EXPENSE, blnEOF), 2, False)
      pData(CONST_PART_EXPENSE) = Format_Number(GetParam(out_PART_EXPENSE, lng_PART_EXPENSE, blnEOF), 2, False)
      pData(CONST_BUDGET_APPROVE) = val(pData(CONST_BUDGET_REPAIR)) + val(pData(CONST_BUDGET_PART))
      pData(CONST_ALL_EXPENSE) = val(pData(CONST_REPAIR_EXPENSE)) + val(pData(CONST_PART_EXPENSE))
      pData(CONST_COUNT_NOTREPAIR) = val(pData(CONST_COUNT_PLAN)) - val(pData(CONST_COUNT_REPAIR))
      pData(CONST_BUDGET_REMAIN) = val(pData(CONST_BUDGET_APPROVE)) - val(pData(CONST_ALL_EXPENSE))
      'pData(CONST_TOTAL) = str(CLng(pData(CONST_EST_PART_EXPENSE)) + CLng(pData(CONST_EST_REPAIR_EXPENSE)))
      'pData(CONST_ORG_CODE_REPAIR) = Trim$(GetParam(out_ORG_CODE_REPAIR, lng_ORG_CODE_REPAIR, blnEOF))
      'pData(CONST_ORG_CODE_REPAIR) = IIf(pData(CONST_ORG_CODE_REPAIR) <> "", Format_OrgAddress(pData(CONST_ORG_CODE_REPAIR), True), pData(CONST_ORG_CODE_REPAIR))
      
      Call GetData(pData)
      Call PrintDetail(i)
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
   sCaption2 = "|" & "แยกตามหน่วยงานที่ซ่อมปรับปรุงสภาพ|วันที่พิมพ์ :" & space$(2) & Left$(mPara("DATETIME"), 16) & VSP_NEW_LINE
   sCaption3 = "|ประจำปีงบประมาณ " & mPara("BUDGET_YEAR") & "|"
   

With mVSP
      
      lngFSize = .fontSize
      blnFBold = .fontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMETOP
      .fontSize = G_FONTSIZETOP  ' 16
      .fontBold = G_FONTBOLDTOP
      .TableBorder = tbNone
     
     
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT1, "", sCaption1, mCol, , , , , False, True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable
       
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT2, "", sCaption2, mCol, , , , , False, True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 1)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 1)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable
     
     .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT2, "", sCaption3, mCol, , , , , False, True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
      .EndTable
         
     .FreeLine
     .fontSize = lngFSize
     .fontBold = blnFBold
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

Dim sCaption1 As String
Dim sCaption2 As String

With mVSP

   lngFSize = .fontSize
   blnFBold = .fontBold
   tblBorder = .TableBorder
   
   .TableBorder = tbNone
   .fontSize = 12 'G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   .fontBold = False
      
   If Trim$(mPara("ORG_CODE_SCODE_FROM")) <> gConstOrgFormat Then
        If Trim$(mPara("ORG_CODE_SCODE_TO")) = Trim$(mPara("ORG_CODE_SCODE_FROM")) Then
            sCaption = "เงื่อนไข:|ศูนย์เครื่องจักรกล " & mPara("ORG_CODE_SCODE_FROM") & "  : " & mPara("ORG_NAME_FROM")
        Else
            sCaption = "เงื่อนไข:|ศูนย์เครื่องจักรกล จาก : " & mPara("ORG_CODE_SCODE_FROM") & "  ถึง :" & mPara("ORG_CODE_SCODE_TO")
        End If
   Else
        sCaption = "เงื่อนไข:|"
   End If
   
   Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption, mCol, , , , , , True)
         
   .fontSize = lngFSize
   .fontBold = blnFBold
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

   lngFSize = .fontSize
   blnFBold = .fontBold
   tblBorder = .TableBorder
   lngstartY = .currentY
   lngLineSpacing = .LineSpacing
   
   .FontName = G_FONTNAMEHEADER
   .fontSize = 12 'G_FONTSIZEHEADER
   .fontBold = G_FONTBOLDHEADER
       
   .TableBorder = tbColumns
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   '########################  Line 1 ##################################
   
   sCaption = "ลำดับ|ศูนย์เครื่องจักรกล|จำนวน|จำนวนเงิน|จำนวน|จำนวนเงิน|จำนวน|จำนวนเงิน" & VSP_NEW_LINE
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol, mCol, , , , , True)
   
   '########################  Line 2 ##################################
   sCaption = "ที่|ที่ซ่อมปรับปรุงสภาพ|เครื่องจักรกล|ที่ได้รับอนุมัติ|เครื่องจักรกล|ที่ใช้ไป|เครื่องจักรกล|ที่เหลือ" & VSP_NEW_LINE
   
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol, , , , , , True)
   '########################  Line 3 ##################################
   sCaption = "||ที่ได้รับอนุมัติ|(บาท)|ที่ซ่อมแล้ว|(บาท)|ที่ยังไม่ได้ซ่อม|(บาท)" & VSP_NEW_LINE
   
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol, , , , , , True)
   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.MarginLeft, mVSP.currentY
   .DrawLine mVSP.PageWidth - mVSP.MarginRight, lngstartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   
   .LineSpacing = lngLineSpacing
   .fontSize = lngFSize
   .fontBold = blnFBold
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

   mReport(0).No = mReport(1).No
   mReport(0).ORG_CODE_SCODE = mReport(1).ORG_CODE_SCODE
   mReport(0).ORG_NAME = mReport(1).ORG_NAME
   mReport(0).COUNT_PLAN = mReport(1).COUNT_PLAN
   mReport(0).BUDGET_REPAIR = mReport(1).BUDGET_REPAIR
   mReport(0).BUDGET_PART = mReport(1).BUDGET_PART
   mReport(0).COUNT_REPAIR = mReport(1).COUNT_REPAIR
   mReport(0).REPAIR_EXPENSE = mReport(1).REPAIR_EXPENSE
   mReport(0).PART_EXPENSE = mReport(1).PART_EXPENSE
   mReport(0).BUDGET_APPROVE = mReport(1).BUDGET_APPROVE
   mReport(0).ALL_EXPENSE = mReport(1).ALL_EXPENSE
   mReport(0).COUNT_NOTREPAIR = mReport(1).COUNT_NOTREPAIR
   mReport(0).BUDGET_REMAIN = mReport(1).BUDGET_REMAIN
   'mReport(0).ORG_CODE_REPAIR = mReport(1).ORG_CODE_REPAIR
   
   mReport(1).No = pData(CONST_NO)
   mReport(1).ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   mReport(1).ORG_NAME = pData(CONST_ORG_NAME)
   mReport(1).COUNT_PLAN = pData(CONST_COUNT_PLAN)
   mReport(1).BUDGET_REPAIR = pData(CONST_BUDGET_REPAIR)
   mReport(1).BUDGET_PART = pData(CONST_BUDGET_PART)
   mReport(1).COUNT_REPAIR = pData(CONST_COUNT_REPAIR)
   mReport(1).REPAIR_EXPENSE = pData(CONST_REPAIR_EXPENSE)
   mReport(1).PART_EXPENSE = pData(CONST_PART_EXPENSE)
   mReport(1).BUDGET_APPROVE = pData(CONST_BUDGET_APPROVE)
   mReport(1).ALL_EXPENSE = pData(CONST_ALL_EXPENSE)
   mReport(1).COUNT_NOTREPAIR = pData(CONST_COUNT_NOTREPAIR)
   mReport(1).BUDGET_REMAIN = pData(CONST_BUDGET_REMAIN)
   'mReport(1).ORG_CODE_REPAIR = pData(CONST_ORG_CODE_REPAIR)
   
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
Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String


'   lngMaxRow = val(mVSP.CurrentPage) * val(CONST_MAX_ROW)
'
'   If index > lngMaxRow Then   'check ว่า จำนวน record มากกว่าในแต่ละหน้าหรือยัง
'      'mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'      mVSP.NewPage
'   End If
   
   
   If index = 1 Then  '  แถวแรก
      startY = mVSP.currentY
      
   End If
   startY = mVSP.currentY
   'pData(CONST_COUNT_NOTREPAIR) = "" 'str(CLng(pData(CONST_COUNT_PLAN)) + CLng(pData(CONST_COUNT_REPAIR)))
      'pData(CONST_BUDGET_REMAIN) = "" 'str(CLng(pData(CONST_BUDGET_APPROVE)) + CLng(pData(CONST_ALL_EXPENSE)))
      
   sDetail = mReport(1).No & "|"
   sDetail = sDetail & mReport(1).ORG_CODE_SCODE & " : " & mReport(1).ORG_NAME & "|"
   sDetail = sDetail & Format_Number(mReport(1).COUNT_PLAN, 0, True) & "|"
   sDetail = sDetail & Format_Number(mReport(1).BUDGET_APPROVE, 2, True) & "|"
   sDetail = sDetail & Format_Number(mReport(1).COUNT_REPAIR, 0, True) & "|"
   sDetail = sDetail & Format_Number(mReport(1).ALL_EXPENSE, 2, True) & "|"
   sDetail = sDetail & Format_Number(mReport(1).COUNT_NOTREPAIR, 0, True) & "|"
   sDetail = sDetail & Format_Number(mReport(1).BUDGET_REMAIN, 2, True) & "|" & VSP_NEW_LINE
   
'   If lngTextHeight + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
'      If mVSP.SaveFile Then
'        If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
'      End If
'      Call PrintFooter
'      If mVSP.SaveFile Then
'         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
'      End If
'      mVSP.NewPage
'   End If

   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + 300))

   total_BUDGET_APPROVE = total_BUDGET_APPROVE + val(Format_Number(mReport(1).BUDGET_APPROVE, 2, False))
   total_ALL_EXPENSE = total_ALL_EXPENSE + val(Format_Number(mReport(1).ALL_EXPENSE, 2, False))
   total_BUDGET_REMAIN = total_BUDGET_REMAIN + val(Format_Number(mReport(1).BUDGET_REMAIN, 2, False))
   total_COUNT_PLAN = total_COUNT_PLAN + val(Format_Number(mReport(1).COUNT_PLAN, 0, False))
   total_COUNT_REPAIR = total_COUNT_REPAIR + val(Format_Number(mReport(1).COUNT_REPAIR, 0, False))
   total_COUNT_NOTREPAIR = total_COUNT_NOTREPAIR + val(Format_Number(mReport(1).COUNT_NOTREPAIR, 0, False))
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
   Call mVSP.AddTable(CONST_FORMAT_TABLE_DETAIL, "", sDetail, mCol, , , , , , True)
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
   blnFBold = .fontBold
   lngFSize = .fontSize
   tblBorder = .TableBorder
'***************************************************
   
      .FontName = G_FONTNAMEBOTTOM
      .fontSize = G_FONTSIZEBOTTOM
      .fontBold = G_FONTBOLDBOTTOM
      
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
   .fontBold = blnFBold
   .fontSize = lngFSize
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
   sDetail = "|รวม|" & Format_Number(CStr(total_COUNT_PLAN), 0, True) & "|" & Format_Number(CStr(total_BUDGET_APPROVE), 2, True) & "|"
   sDetail = sDetail & Format_Number(CStr(total_COUNT_REPAIR), 0, True) & "|" & Format_Number(CStr(total_ALL_EXPENSE), 2, True) & "|"
   sDetail = sDetail & Format_Number(CStr(total_COUNT_NOTREPAIR), 0, True) & "|" & Format_Number(CStr(total_BUDGET_REMAIN), 2, True)
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .fontBold
   lngFSize = .fontSize
   tblBorder = .TableBorder
'***************************************************
   .fontBold = False
   .fontSize = 10
   .TableBorder = tbTopBottom
   
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + 300))
   
   Call .AddTable(CONST_FORMAT_TABLE_DETAIL, "", sDetail, mCol, , , , , , True)
   
'*******************คืนค่า**************************
   .fontBold = blnFBold
   .fontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub

