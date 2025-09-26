VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR307"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR307"
Private Const REPORT_NAME As String = "รายงานเครื่องจักรกลที่ครบกำหนดบำรุงรักษาและบริการหล่อลื่น"
Private Const SCREEN_ID As String = "EMSR307"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long

Private Const SizeFontHead = 16
Private Const SizeFontHead2 = 14
Private Const SizeFontCondition = 14
Private Const SizeFontTable = 14
Private Const SizeFontDetail = 14
Private Const SizeFontFooter = 12

Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean

Private mblnNewPage As Boolean

Private Const CONST_FORMAT_TABLE = " ^10|^10|^25|^25|^20|^15|^20|^20|^25" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "^10|^10|>25|^25|<20|>15|>20|>20|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT = "<20|^60|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<33|^34|>33" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT = "<15|<90" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT2 = "<5|<95" & VSP_NEW_LINE

Private Type EMSR307
   ROW_COUNT As String
   DOH_ID As String
   DOH_NO As String
   METER_DEFINE As String
   SERVICE_CODE As String
   PERCENT_CLOSEUP As String
   ORG_ID_OWNER As String
   ORG_CODE_SCODE_OWNER As String
   ORG_PRV_OPERATE As String
   ORG_CODE_SCODE_SERVICE As String
   METER_LAST_T As String
   METER_LAST_D As String
   IN_WARRANTY As String
   WARRANTY_EXP_DATE As String
   WARRANTY_METER As String
   LUBRICATE_CYCLE As String
End Type

Private mBudgetEquipTypeDesc As String

Private mReport As EMSR307

Private Const CONST_COL_COUNT = 16
Private Const CONST_ROW_COUNT = 0               'จำนวน Record   Number(5)
Private Const CONST_DOH_ID = 1                  '[n]   Id ของเครื่องจักร Number(9)
Private Const CONST_DOH_NO = 2                  '[n]   หมายเลขเครื่องจักร   Varchar2(14)
Private Const CONST_METER_DEFINE = 3            '[n]   มิเตอร์กำหนดบริการ   number(9)
Private Const CONST_SERVICE_CODE = 4            '[n]   รหัสบริการ  char(2)
Private Const CONST_PERCENT_CLOSEUP = 5         'เปอร์เซ็นต์ใกล้ครบกำหนด Number(2,1)
Private Const CONST_ORG_ID_OWNER = 6            '[n]   Id ของหน่วยงานต้นสังกัด Number(9)
Private Const CONST_ORG_CODE_SCODE_OWNER = 7    '[n] รหัสหน่วยงาน (code - sub code)EX. 520-00  VARCHAR2(5)
Private Const CONST_ORG_PRV_OPERATE = 8         '[n]   Y: ให้แขวงดำเนินการN: ไม่ให้แขวงดำเนินการ Char(1)
Private Const CONST_ORG_CODE_SCODE_SERVICE = 9  '[n] รหัสหน่วยงานอื่นที่ดำเนินการ  VARCHAR2(5)
Private Const CONST_METER_LAST_T = 10           '[n]   มิเตอร์สะสมล่าสุด Number(9)
Private Const CONST_METER_LAST_D = 11           '[n]   มิเตอร์ที่อ่านได้ล่าสุด Number(9)
Private Const CONST_IN_WARRANTY = 12            '[n] Y: อยู่ในประกันN: ไม่อยู่ในประกัน
Private Const CONST_WARRANTY_EXP_DATE = 13      '[n] วันที่หมดอายุประกัน  Date
Private Const CONST_WARRANTY_METER = 14         '[n] มิเตอร์ประกัน  Number(9)
Private Const CONST_LUBRICATE_CYCLE = 15        '[n]   รอบบริการหล่อลื่น Number(9)

Private mblLastPage As Boolean

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mPara = New Collection
   
   mblnNewPage = True
   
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
Dim strTemp As String

   If Not mblnNewPage Then GoTo BEFORE_EXIT
   
   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If
   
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
Dim ServiceName As String
Dim blnEOF As Boolean
Dim i As Long

Dim in_DOH_NO As String
Dim in_FROM_ORG_ID As String
Dim in_TO_ORG_ID As String
Dim in_FROM_EQ_TYPE_CODE As String
Dim in_TO_EQ_TYPE_CODE As String                'Id ของหน่วยงาน Login Number(9)
Dim in_rent_org_id As String              'Id ของหน่วยงานผู้เช่า   Number(9)
Dim in_BUDGET_EQUIP_TYPE As String        'รหัสประเภทเงินเครื่องจักร  Char(1)
Dim in_SP_ID As String                    'Id ชนิดเครื่องจักร   Number(9)
Dim in_SRH_SCROPE  As String              'เปอร์เซ็นต์ใกล้ครบกำหนด Number(2)

Dim out_RECORD_COUNT   As String             ' Record   Number(5)
Dim out_DOH_ID As String                  '[n]   Id ของเครื่องจักร Number(9)
Dim out_doh_no As String                  '[n]   หมายเลขเครื่องจักร   Varchar2(14)
Dim out_METER_DEFINE As String            '[n]   มิเตอร์กำหนดบริการ   number(9)
Dim out_SERVICE_CODE As String            '[n]   รหัสบริการ  char(2)
Dim out_PERCENT_CLOSEUP   As String       '[n]เปอร์เซ็นต์ใกล้ครบกำหนด Number(2,1)
Dim out_ORG_ID_OWNER As String            '[n]   Id ของหน่วยงานต้นสังกัด Number(9)
Dim out_ORG_CODE_SCODE_OWNER As String    '[n] รหัสหน่วยงาน (code - sub code)EX. 520-00  VARCHAR2(5)
Dim out_ORG_CODE_SCODE_SERVICE As String  '[n] รหัสหน่วยงานอื่นที่ดำเนินการ  VARCHAR2(5)
Dim out_METER_LAST_T As String            '[n]   มิเตอร์สะสมล่าสุด Number(9)
Dim out_METER_LAST_D As String            '[n]   มิเตอร์ที่อ่านได้ล่าสุด Number(9)
Dim out_IN_WARRANTY As String             '[n] Y: อยู่ในประกันN: ไม่อยู่ในประกัน
Dim out_WARRANTY_EXP_DATE As String       '[n] วันที่หมดอายุประกัน  Date
Dim out_WARRANTY_METER As String          '[n] มิเตอร์ประกัน  Number(9)
Dim out_LUBRICATE_CYCLE As String         '[n]   รอบบริการหล่อลื่น Number(9)

Dim lng_DOH_ID As Long
Dim lng_doh_no As Long
Dim lng_METER_DEFINE As Long
Dim lng_SERVICE_CODE As Long
Dim lng_PERCENT_CLOSEUP   As Long
Dim lng_ORG_ID_OWNER As Long
Dim lng_ORG_CODE_SCODE_OWNER As Long
Dim lng_ORG_CODE_SCODE_SERVICE As Long
Dim lng_METER_LAST_T As Long
Dim lng_METER_LAST_D As Long
Dim lng_IN_WARRANTY As Long
Dim lng_WARRANTY_EXP_DATE As Long
Dim lng_WARRANTY_METER As Long
Dim lng_LUBRICATE_CYCLE As Long

   lng_DOH_ID = 1
   lng_doh_no = 1
   lng_METER_DEFINE = 1
   lng_SERVICE_CODE = 1
   lng_PERCENT_CLOSEUP = 1
   lng_ORG_ID_OWNER = 1
   lng_ORG_CODE_SCODE_OWNER = 1
   lng_ORG_CODE_SCODE_SERVICE = 1
   lng_METER_LAST_T = 1
   lng_METER_LAST_D = 1
   lng_IN_WARRANTY = 1
   lng_WARRANTY_EXP_DATE = 1
   lng_WARRANTY_METER = 1
   lng_LUBRICATE_CYCLE = 1

   Preview_Report = False

   
   in_rent_org_id = Trim$(mPara("RENT_ORG_ID"))
   in_BUDGET_EQUIP_TYPE = Trim$(mPara("BUDGET_EQUIP_TYPE"))
   in_SP_ID = Trim$(mPara("SP_ID"))
   in_SRH_SCROPE = Trim$(mPara("SRH_SCROPE"))

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_ID_FROM", in_rent_org_id) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SP_ID", in_SP_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SRH_SCROPE", in_SRH_SCROPE) Then GoTo BEFORE_EXIT

   ServiceName = "E3_SrhLubricateSchedule"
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

   out_RECORD_COUNT = SASDGetValue(gSASc, rcode, "RECORD_COUNT")

   Call SetFormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   ReDim pData(CONST_COL_COUNT - 1)

   For i = 0 To val(out_RECORD_COUNT) - 1
   
      out_DOH_ID = SASDGetValue(gSASc, rcode, "DOH_ID[" & Trim$(str(i)) & "]")
      out_doh_no = SASDGetValue(gSASc, rcode, "DOH_NO[" & Trim$(str(i)) & "]")
      out_METER_DEFINE = SASDGetValue(gSASc, rcode, "METER_DEFINE[" & Trim$(str(i)) & "]")
      out_SERVICE_CODE = SASDGetValue(gSASc, rcode, "SERVICE_CODE[" & Trim$(str(i)) & "]")
      out_PERCENT_CLOSEUP = SASDGetValue(gSASc, rcode, "PERCENT_CLOSEUP[" & Trim$(str(i)) & "]")
      out_ORG_ID_OWNER = SASDGetValue(gSASc, rcode, "ORG_ID_OWNER[" & Trim$(str(i)) & "]")
      out_ORG_CODE_SCODE_OWNER = SASDGetValue(gSASc, rcode, "ORG_CODE_SCODE_OWNER[" & Trim$(str(i)) & "]")
      out_ORG_CODE_SCODE_SERVICE = SASDGetValue(gSASc, rcode, "ORG_CODE_SCODE_SERVICE[" & Trim$(str(i)) & "]")
      out_METER_LAST_T = SASDGetValue(gSASc, rcode, "METER_LAST_T[" & Trim$(str(i)) & "]")
      out_METER_LAST_D = SASDGetValue(gSASc, rcode, "METER_LAST_D[" & Trim$(str(i)) & "]")
      out_IN_WARRANTY = SASDGetValue(gSASc, rcode, "IN_WARRANTY[" & Trim$(str(i)) & "]")
      out_WARRANTY_EXP_DATE = SASDGetValue(gSASc, rcode, "WARRANTY_EXP_DATE[" & Trim$(str(i)) & "]")
      out_WARRANTY_METER = SASDGetValue(gSASc, rcode, "WARRANTY_METER[" & Trim$(str(i)) & "]")
      out_LUBRICATE_CYCLE = SASDGetValue(gSASc, rcode, "LUBRICATE_CYCLE[" & Trim$(str(i)) & "]")

      pData(CONST_ROW_COUNT) = out_RECORD_COUNT
      pData(CONST_DOH_ID) = out_DOH_ID
      pData(CONST_DOH_NO) = Format_Machine(out_doh_no)
      pData(CONST_METER_DEFINE) = out_METER_DEFINE
      pData(CONST_SERVICE_CODE) = out_SERVICE_CODE
      pData(CONST_PERCENT_CLOSEUP) = Format_Number(out_PERCENT_CLOSEUP)
      pData(CONST_ORG_ID_OWNER) = out_ORG_ID_OWNER
      pData(CONST_ORG_CODE_SCODE_OWNER) = Format_OrgAddress(out_ORG_CODE_SCODE_OWNER)
      pData(CONST_ORG_CODE_SCODE_SERVICE) = out_ORG_CODE_SCODE_SERVICE
      pData(CONST_METER_LAST_T) = out_METER_LAST_T
      pData(CONST_METER_LAST_D) = out_METER_LAST_D
      pData(CONST_IN_WARRANTY) = out_IN_WARRANTY
      pData(CONST_WARRANTY_EXP_DATE) = out_WARRANTY_EXP_DATE
      pData(CONST_WARRANTY_METER) = out_WARRANTY_METER
      pData(CONST_LUBRICATE_CYCLE) = out_LUBRICATE_CYCLE

      Call GetData(pData)
      Call PrintDetail(i)

   Next
   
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
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String

   
'   sCaption1 = "|" & REPORT_NAME & "|หน้าที่" & space$(2) & mVSP.CurrentPage & ";"
   sCaption1 = "|" & REPORT_NAME & "|" & VSP_NEW_LINE
   sCaption2 = mBudgetEquipTypeDesc & "||วันที่พิมพ์ :" & space$(2) & Left$(mPara("DATETIME"), 16) & VSP_NEW_LINE

   
   With mVSP
      
   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
     
   .TableBorder = tbNone
     
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
     
   .StartTable
      Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption1, mCol, , , , , , True)
      Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
      Call .TableCell(14, tcFontSize, 1, 3)
      Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
   .EndTable
    
   .StartTable
      Call .AddTable(CONST_FORMAT_HEADER_REPORT2, "", sCaption2, mCol, , , , , , True)
      Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
      Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
      Call .TableCell(14, tcFontSize, 1, 1)
      Call .TableCell(14, tcFontSize, 1, 3)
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


Private Function PrintHeaderCondition()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String, sCaption3 As String, sCaption4  As String, sCaption5 As String
Dim strTemp As String

Dim blPrintCondition As Boolean 'Flag Print "เงื่อนไข"


With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   
   .TableBorder = tbNone
   .FontSize = G_FONTSIZEHEADER
   .FontName = G_FONTNAMEHEADER
   .FontBold = G_FONTBOLDHEADER
   
   sCaption1 = "ศูนย์เครื่องจักรกล จาก|" & mPara("ORG_CODE_SCODE") & space$(1) & ":" & space$(1) & mPara("ORG_NAME") & " ถึง " & mPara("ORG_CODE_SCODE_TO") & space$(1) & ":" & space$(1) & mPara("ORG_NAME_TO") & "|" & VSP_NEW_LINE
   
   Select Case mPara("SP_ID")
      Case 1
         sCaption2 = "เครื่องจักรกลมีมิเตอร์"
      Case 2
         sCaption2 = "เครื่องจักรกลขนาดเล็ก"
      Case 3
         sCaption2 = "ยานพาหนะ"
   End Select
   sCaption2 = "|ชนิดเครื่องจักรกล " & sCaption2 & "|" & VSP_NEW_LINE
   sCaption3 = "|% ที่ใกล้กำหนดฯ " & mPara("SRH_SCROPE") & " %" & "|" & VSP_NEW_LINE
   
   
   Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
   
   
   
   If Len(mPara("SP_ID")) > 0 Then
      Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", PrintTextCondition(blPrintCondition) & sCaption2, mCol, , , , , , True)
   End If
   If Len(mPara("SRH_SCROPE")) > 0 Then
      Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", PrintTextCondition(blPrintCondition) & sCaption3, mCol, , , , , , True)
   End If

   
   
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder

End With

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderCondition")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderCondition", gErrhandler.LastErrMsg
End Function



Private Sub PrintHeaderTable()
On Error GoTo ErrHandle

Dim sCaption As String
   mVSP.TableBorder = tbAll
   mVSP.FontSize = SizeFontTable
   mVSP.FontBold = False
   sCaption = "ลำดับที่|สังกัด|สถานที่ปฏิบัติงาน|หมายเลขเครื่องจักรกล|อยู่ในประกัน|รหัสบริการ|มิเตอร์ที่กำหนด|มิเตอร์สะสม|%ใกล้กำหนดเมื่อเทียบกับ ค่ามาตราฐาน"
   Call mVSP.AddTable(CONST_FORMAT_TABLE, "", sCaption, mCol, , , , , , True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub
Private Sub GetData(pData() As String)
On Error GoTo ErrHandle

     mReport.ROW_COUNT = pData(CONST_ROW_COUNT)
     mReport.DOH_ID = pData(CONST_DOH_ID)
     mReport.DOH_NO = pData(CONST_DOH_NO)
     mReport.METER_DEFINE = pData(CONST_METER_DEFINE)
     mReport.SERVICE_CODE = pData(CONST_SERVICE_CODE)
     mReport.PERCENT_CLOSEUP = pData(CONST_PERCENT_CLOSEUP)
     mReport.ORG_ID_OWNER = pData(CONST_ORG_ID_OWNER)
     mReport.ORG_CODE_SCODE_OWNER = pData(CONST_ORG_CODE_SCODE_OWNER)
     mReport.ORG_PRV_OPERATE = pData(CONST_ORG_PRV_OPERATE)
     mReport.ORG_CODE_SCODE_SERVICE = pData(CONST_ORG_CODE_SCODE_SERVICE)
     mReport.METER_LAST_T = pData(CONST_METER_LAST_T)
     mReport.METER_LAST_D = pData(CONST_METER_LAST_D)
     mReport.IN_WARRANTY = pData(CONST_IN_WARRANTY)
     mReport.WARRANTY_EXP_DATE = pData(CONST_WARRANTY_EXP_DATE)
     mReport.WARRANTY_METER = pData(CONST_WARRANTY_METER)
     mReport.LUBRICATE_CYCLE = pData(CONST_LUBRICATE_CYCLE)
   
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
Dim InWarranty As String
Dim METER As String

   If mReport.IN_WARRANTY = FLAG_Y Then
      InWarranty = "อยู่ในประกัน"
   Else
      InWarranty = "ไม่อยู่ในประกัน"
   End If
   METER = FormatMeter(mReport.METER_LAST_T, mReport.METER_LAST_D)
   sDetail = str(index + 1) & "|" & mReport.ORG_CODE_SCODE_OWNER & "|" & _
                                 mReport.ORG_CODE_SCODE_SERVICE & "|" & _
                                 mReport.DOH_NO & "|" & _
                                 InWarranty & "|" & _
                                 mReport.SERVICE_CODE & "|" & _
                                 mReport.METER_DEFINE & "|" & _
                                 METER & "|" & _
                                 mReport.PERCENT_CLOSEUP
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




