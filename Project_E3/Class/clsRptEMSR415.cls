VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR415"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSR415"
Private Const REPORT_NAME As String = "รายงานสรุปค่าใช้จ่ายในการบริหารเครื่องจักรกล รายเครื่องจักร"
Private Const SCREEN_ID As String = "EMSR415"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mCol() As Long
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean

Private mBudgetEquipTypeDesc As String

Private lngStartCurrentX As Double
Private lngStartCurrentY As Double

Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean


Private Type mDataType
   DOH_ID As String
   DOH_NO  As String
   MAJOR_SERVICE As String
   MAJOR_PART As String
   REPAIR_SERVICE As String
   REPAIR_PART As String
   LUBRICATE As String
   BATTERY As String
   MISC As String
   FILTER As String
   WHEEL As String
   BLADE As String
   COMPONENT As String
   EMERGENCY As String
   total As String
End Type

Private mReport As mDataType

Private Const C_DOH_ID = 0
Private Const C_DOH_NO = 1
Private Const C_MAJOR_SERVICE = 2
Private Const C_MAJOR_PART = 3
Private Const C_REPAIR_SERVICE = 4
Private Const C_REPAIR_PART = 5
Private Const C_LUBRICATE = 6
Private Const C_BATTERY = 7
Private Const C_MISC = 8
Private Const C_FILTER = 9
Private Const C_WHEEL = 10
Private Const C_BLADE = 11
Private Const C_COMPONENT = 12
Private Const C_EMERGENCY = 13
Private Const C_TOTAL = 14


Private Const C_COLUMN = 15

Private Const CONST_FORMAT_TABLE = "^19|^15|^15|^15|^15|^15|^15|^15|^15|^15|^15|^15|^15|^17" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_DETAIL = "^19|>15|>15|>15|>15|>15|>15|>15|>15|>15|>15|>15|>15|>17" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_TOTAL = " >19|>15|>15|>15|>15|>15|>15|>15|>15|>15|>15|>15|>15|>17" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT = "<20|^60|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<30|^35|>35" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT = "<9|<91" & VSP_NEW_LINE

Private mblLastPage As Boolean

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   mblnPrintHeader = True
   mblnNewPage = True

   Set mParam = New Collection
   
   mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Exit Sub

ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub



Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Property Set clsReport_CGridArray(RHS As CGrdArray)
End Property

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle
    Call mParam.Add(Item, Key)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub
Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
BEFORE_EXIT:
    Exit Property
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_VSPrinter")
    err.Raise gErrhandler.LastErrNo, "clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property
Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    
    
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
End Function

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg

End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg

End Function

Private Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Previews = Preview_Report(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Preview_Report(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg

End Function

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
   If Trim(mParam("ORG_FULLCODE_FROM")) <> "" And Trim(mParam("ORG_FULLCODE_FROM")) <> gConstOrgAddressFormat Then
      If Trim(mParam("ORG_FULLCODE_TO")) <> "" And Trim(mParam("ORG_FULLCODE_TO")) <> gConstOrgAddressFormat Then
         sCaption1 = "ศูนย์เครื่องจักรกล|" & mParam("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_FROM") & "  ถึง " & mParam("ORG_FULLCODE_TO") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_TO") & VSP_NEW_LINE
         Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
      Else
         sCaption1 = "ศูนย์เครื่องจักรกล|" & mParam("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_FROM") & VSP_NEW_LINE
         Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
      End If
   End If
   
'   If Trim(mParam("ORG_FULLCODE_FROM")) <> "" Or Trim(mParam("ORG_FULLCODE_FROM")) <> gConstOrgAddressFormat Then
'      sCaption1 = "ศูนย์เครื่องจักรกล|" & mParam("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_FROM") & ";"
'      Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
'   ElseIf Trim(mParam("ORG_FULLCODE_FROM")) = "" Or Trim(mParam("ORG_FULLCODE_FROM")) = gConstOrgAddressFormat Then
'      sCaption1 = "ศูนย์เครื่องจักรกล|" & mParam("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_FROM") & "  ถึง " & mParam("ORG_FULLCODE_TO") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_TO") & ";"
'      Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
'   End If
   
   If Len(mParam("EQ_TYPE_CODE_FROM")) > 0 Then
      If Len(mParam("EQ_TYPE_CODE_TO")) > 0 Then
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักร : " & mParam("EQ_TYPE_CODE_FROM") & " : " & mParam("EQ_TYPE_NAME_FROM") & " ถึง " & mParam("EQ_TYPE_CODE_TO") & " : " & mParam("EQ_TYPE_NAME_TO"), mCol, , , , , , True)
      Else
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักร : " & mParam("EQ_TYPE_CODE_FROM") & " : " & mParam("EQ_TYPE_NAME_FROM"), mCol, , , , , , True)
      End If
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


Private Function Preview_Report(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim RECORD_COUNT As Long
   Dim count As Long
   Dim pData() As String
   Dim strprint As String
   
   Dim in_BUDGET_EQUIP_TYPE As String
   Dim in_ORG_FULLCODE_FROM As String
   Dim in_ORG_FULLCODE_TO As String
   Dim in_year_month_from As String
   Dim in_year_month_to As String
   Dim IN_EQ_TYPE_CODE_FROM As String
   Dim IN_EQ_TYPE_CODE_TO As String
   
   Dim out_row_count As String
   Dim out_DOH_ID As String
   Dim out_doh_no As String
   Dim out_major_service As String
   Dim out_major_part As String
   Dim out_repair_service As String
   Dim out_repair_part As String
   Dim out_lubricate As String
   Dim out_misc As String
   Dim out_filter As String
   Dim out_wheel As String
   Dim out_blade As String
   Dim out_total As String
   Dim out_battery As String
   Dim out_component As String
   Dim out_emergency As String
   
   Dim lng_row_count As Long
   Dim lng_DOH_ID As Long
   Dim lng_doh_no As Long
   Dim lng_major_service As Long
   Dim lng_major_part As Long
   Dim lng_repair_service As Long
   Dim lng_repair_part As Long
   Dim lng_lubricate As Long
   Dim lng_misc As Long
   Dim lng_filter As Long
   Dim lng_wheel As Long
   Dim lng_blade As Long
   Dim lng_total As Long
   Dim lng_battery As Long
   Dim lng_component As Long
   Dim lng_emergency As Long
   
   Dim dblSumToTal() As Double
   
   
   
   
   Dim blnEOF As Boolean
   
   
      Preview_Report = False
      
      in_BUDGET_EQUIP_TYPE = Trim$(mParam("BUDGET_EQUIP_TYPE"))
      in_ORG_FULLCODE_FROM = Trim$(mParam("ORG_FULLCODE_FROM"))
      in_ORG_FULLCODE_TO = Trim$(mParam("ORG_FULLCODE_TO"))
      in_ORG_FULLCODE_FROM = Replace(in_ORG_FULLCODE_FROM, "-", "")
      in_ORG_FULLCODE_TO = Replace(in_ORG_FULLCODE_TO, "-", "")
      in_year_month_from = mParam("YEAR_MONTH_FROM")
      in_year_month_to = mParam("YEAR_MONTH_TO")
      IN_EQ_TYPE_CODE_FROM = mParam("EQ_TYPE_CODE_FROM")
      IN_EQ_TYPE_CODE_TO = mParam("EQ_TYPE_CODE_TO")
      
      pSASD = gSASc.SASDAlloc
      If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
      If in_ORG_FULLCODE_FROM <> "" And Trim$(mParam("ORG_FULLCODE_FROM")) <> gConstOrgAddressFormat Then
         If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_FROM", in_ORG_FULLCODE_FROM) Then GoTo BEFORE_EXIT
      End If
      If in_ORG_FULLCODE_TO <> "" And Trim$(mParam("ORG_FULLCODE_TO")) <> gConstOrgAddressFormat Then
         If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_TO", in_ORG_FULLCODE_TO) Then GoTo BEFORE_EXIT
      End If
      If Len(Trim$(in_year_month_from)) > 0 Then
         If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH_FROM", in_year_month_from) Then GoTo BEFORE_EXIT
      End If
      If Len(Trim$(in_year_month_to)) > 0 Then
         If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH_TO", in_year_month_to) Then GoTo BEFORE_EXIT
      End If
      If Len(Trim$(IN_EQ_TYPE_CODE_FROM)) > 0 Then
         If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_FROM", IN_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
      End If
      If Len(Trim$(IN_EQ_TYPE_CODE_TO)) > 0 Then
         If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", IN_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
      End If
      If Not CallService(gSASc, "E4_RepEMSR415", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      
      sData = gSASc.SASDGetValue(rcode, RET_CODE)
      If val(sData) = RET_DATA_NOT_FOUND Then
         Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   '      GoTo BEFORE_EXIT
      ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
         sData = gSASc.SASDGetValue(rcode, RET_MSG)
         Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
         GoTo BEFORE_EXIT
      End If
      
         
      out_doh_no = gSASc.SASDGetValue(rcode, "DOH_NO")
      out_major_service = gSASc.SASDGetValue(rcode, "MAJOR_SERVICE")
      out_major_part = gSASc.SASDGetValue(rcode, "MAJOR_PART")
      out_repair_service = gSASc.SASDGetValue(rcode, "REPAIR_SERVICE")
      out_repair_part = gSASc.SASDGetValue(rcode, "REPAIR_PART")
      out_lubricate = gSASc.SASDGetValue(rcode, "LUBRICATE")
      out_misc = gSASc.SASDGetValue(rcode, "MISC")
      out_filter = gSASc.SASDGetValue(rcode, "FILTER")
      out_wheel = gSASc.SASDGetValue(rcode, "WHEEL")
      out_blade = gSASc.SASDGetValue(rcode, "BLADE")
      out_total = gSASc.SASDGetValue(rcode, "TOTAL")
      out_battery = gSASc.SASDGetValue(rcode, "BATTERY")
      out_component = gSASc.SASDGetValue(rcode, "COMPONENT")
      out_emergency = gSASc.SASDGetValue(rcode, "EMERGENCY")
      out_row_count = val(gSASc.SASDGetValue(rcode, "ROW_COUNT"))
      ReDim pData(C_COLUMN - 1) As String
      
      Call SET_FormatPage
      mVSP.newlineSymbol = VSP_NEW_LINE
      mVSP.TableSep = VSP_TABLE_SEP
      mVSP.StartDoc
      mVSP.FontName = G_FONTNAMEDETAIL
      mVSP.FontSize = 10
      mVSP.FontBold = G_FONTBOLDDETAIL
      
      
      lng_row_count = 1
      lng_DOH_ID = 1
      lng_doh_no = 1
      lng_major_service = 1
      lng_major_part = 1
      lng_repair_service = 1
      lng_repair_part = 1
      lng_lubricate = 1
      lng_misc = 1
      lng_filter = 1
      lng_wheel = 1
      lng_blade = 1
      lng_total = 1
      lng_battery = 1
      lng_component = 1
      lng_emergency = 1
      ReDim dblSumToTal(C_MAJOR_SERVICE To C_TOTAL) As Double
      
      For count = 1 To out_row_count
         pData(C_DOH_NO) = GetParam(out_doh_no, lng_doh_no, blnEOF)
         pData(C_MAJOR_SERVICE) = GetParam(out_major_service, lng_major_service, blnEOF)
         pData(C_MAJOR_PART) = GetParam(out_major_part, lng_major_part, blnEOF)
         pData(C_REPAIR_SERVICE) = GetParam(out_repair_service, lng_repair_service, blnEOF)
         pData(C_REPAIR_PART) = GetParam(out_repair_part, lng_repair_part, blnEOF)
         pData(C_LUBRICATE) = GetParam(out_lubricate, lng_lubricate, blnEOF)
         pData(C_MISC) = GetParam(out_misc, lng_misc, blnEOF)
         pData(C_FILTER) = GetParam(out_filter, lng_filter, blnEOF)
         pData(C_WHEEL) = GetParam(out_wheel, lng_wheel, blnEOF)
         pData(C_BLADE) = GetParam(out_blade, lng_blade, blnEOF)
         pData(C_TOTAL) = GetParam(out_total, lng_total, blnEOF)
         pData(C_BATTERY) = GetParam(out_battery, lng_battery, blnEOF)
         pData(C_COMPONENT) = GetParam(out_component, lng_component, blnEOF)
         pData(C_EMERGENCY) = GetParam(out_emergency, lng_emergency, blnEOF)
         
         dblSumToTal(C_MAJOR_SERVICE) = dblSumToTal(C_MAJOR_SERVICE) + val(Format(pData(C_MAJOR_SERVICE), "###0.00"))
         dblSumToTal(C_MAJOR_PART) = dblSumToTal(C_MAJOR_PART) + val(Format(pData(C_MAJOR_PART), "###0.00"))
         dblSumToTal(C_REPAIR_SERVICE) = dblSumToTal(C_REPAIR_SERVICE) + val(Format(pData(C_REPAIR_SERVICE), "###0.00"))
         dblSumToTal(C_REPAIR_PART) = dblSumToTal(C_REPAIR_PART) + val(Format(pData(C_REPAIR_PART), "###0.00"))
         dblSumToTal(C_LUBRICATE) = dblSumToTal(C_LUBRICATE) + val(Format(pData(C_LUBRICATE), "###0.00"))
         dblSumToTal(C_MISC) = dblSumToTal(C_MISC) + val(Format(pData(C_MISC), "###0.00"))
         dblSumToTal(C_FILTER) = dblSumToTal(C_FILTER) + val(Format(pData(C_FILTER), "###0.00"))
         dblSumToTal(C_WHEEL) = dblSumToTal(C_WHEEL) + val(Format(pData(C_WHEEL), "###0.00"))
         dblSumToTal(C_BLADE) = dblSumToTal(C_BLADE) + val(Format(pData(C_BLADE), "###0.00"))
         dblSumToTal(C_TOTAL) = dblSumToTal(C_TOTAL) + val(Format(pData(C_TOTAL), "###0.00"))
         dblSumToTal(C_BATTERY) = dblSumToTal(C_BATTERY) + val(Format(pData(C_BATTERY), "###0.00"))
         dblSumToTal(C_COMPONENT) = dblSumToTal(C_COMPONENT) + val(Format(pData(C_COMPONENT), "###0.00"))
         dblSumToTal(C_EMERGENCY) = dblSumToTal(C_EMERGENCY) + val(Format(pData(C_EMERGENCY), "###0.00"))
         Call GetData(pData)
         Call PrintDetail
         
         
      
      Next count
      
      strprint = "รวม|" & Format(dblSumToTal(C_MAJOR_SERVICE), "#,##0.00") & "|" & _
                           Format(dblSumToTal(C_MAJOR_PART), "#,##0.00") & "|" & _
                           Format(dblSumToTal(C_REPAIR_SERVICE), "#,##0.00") & "|" & _
                           Format(dblSumToTal(C_REPAIR_PART), "#,##0.00") & "|" & _
                           Format(dblSumToTal(C_LUBRICATE), "#,##0.00") & "|" & _
                           Format(dblSumToTal(C_BATTERY), "#,##0.00") & "|" & _
                           Format(dblSumToTal(C_MISC), "#,##0.00") & "|" & _
                           Format(dblSumToTal(C_FILTER), "#,##0.00") & "|" & _
                           Format(dblSumToTal(C_WHEEL), "#,##0.00") & "|" & _
                           Format(dblSumToTal(C_BLADE), "#,##0.00") & "|" & _
                           Format(dblSumToTal(C_COMPONENT), "#,##0.00") & "|" & _
                           Format(dblSumToTal(C_EMERGENCY), "#,##0.00") & "|" & _
                           Format(dblSumToTal(C_TOTAL), "#,##0.00") & VSP_NEW_LINE
                           
      Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_TOTAL, strprint, mVSP.PageHeight - (mVSP.MarginBottom + 300))
      
      Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_TOTAL, 1, 13)
      Call mVSP.AddTable(CONST_FORMAT_TABLE_TOTAL, " ", strprint, mCol, , , , , , True)
      Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_TOTAL, 1, 13)
   
      
      mblLastPage = True
      
'      Call PrintFooter
      mVSP.EndDoc
      
      Call PrintOverlayPageNo(mVSP)
      
      Preview_Report = True
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sCaption1 As String, sCaption2 As String
   sCaption1 = "หมายเลขเครื่องจักรกล|ค่าจ้างซ่อม" & vbCrLf & "ปรับปรุงสภาพ|อุปกรณ์ซ่อม" & vbCrLf & "ปรับปรุงสภาพ|ค่าจ้างซ่อม|อุปกรณ์ซ่อมบำรุง"
   sCaption1 = sCaption1 & "|ค่าน้ำมันหล่อลื่น|แบตเตอรี่|ของใช้ในโรงงาน|ไส้กรอง|ยาง|ใบมีด|ชิ้นส่วนประกอบ" & vbCrLf & "ซ่อมบำรุง|ซ่อมเร่งด่วน|รวม" & VSP_NEW_LINE
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   .TableBorder = tbAll
   .FontBold = False
   .FontSize = 10
   
   .StartTable
   Call .AddTable(CONST_FORMAT_TABLE, "", sCaption1, mCol)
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


Private Sub PrintDetail()
On Error GoTo ErrHandle

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sDetail As String
   sDetail = mReport.DOH_NO & "|" & mReport.MAJOR_SERVICE & "|" & mReport.MAJOR_PART & "|" & mReport.REPAIR_SERVICE
   sDetail = sDetail & "|" & mReport.REPAIR_PART & "|" & mReport.LUBRICATE & "|" & mReport.BATTERY & "|" & mReport.MISC
   sDetail = sDetail & "|" & mReport.FILTER & "|" & mReport.WHEEL & "|" & mReport.BLADE & "|" & mReport.COMPONENT & "|" & mReport.EMERGENCY & "|" & mReport.total
   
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
   
   Call .AddTable(CONST_FORMAT_TABLE_DETAIL, "", sDetail, mCol)
      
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

Private Sub ClearParam()
On Error GoTo ErrHandle
    Dim i As Integer
    For i = 1 To mParam.count
        mParam.Remove 1
    Next i
    Set mParam = Nothing
    Set mParam = New Collection
    
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub
Private Function GetData(pData() As String) As Boolean
On Error GoTo ErrHandle
   GetData = False
   If Len(pData(C_DOH_NO)) > 0 Then
      mReport.DOH_NO = Format_Machine(pData(C_DOH_NO))
   Else
      mReport.DOH_NO = ""
   End If
   mReport.MAJOR_SERVICE = Format_Number(pData(C_MAJOR_SERVICE))
   mReport.MAJOR_PART = Format_Number(pData(C_MAJOR_PART))
   mReport.REPAIR_SERVICE = Format_Number(pData(C_REPAIR_SERVICE))
   mReport.REPAIR_PART = Format_Number(pData(C_REPAIR_PART))
   mReport.LUBRICATE = Format_Number(pData(C_LUBRICATE))
   mReport.FILTER = Format_Number(pData(C_FILTER))
   mReport.MISC = Format_Number(pData(C_MISC))
   mReport.BLADE = Format_Number(pData(C_BLADE))
   mReport.WHEEL = Format_Number(pData(C_WHEEL))
   mReport.total = Format_Number(pData(C_TOTAL))
   mReport.BATTERY = Format_Number(pData(C_BATTERY))
   mReport.COMPONENT = Format_Number(pData(C_COMPONENT))
   mReport.EMERGENCY = Format_Number(pData(C_EMERGENCY))
   GetData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRecord")
   err.Raise gErrhandler.LastErrNo, "GetRecord", gErrhandler.LastErrMsg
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
   sCaption2 = mBudgetEquipTypeDesc & "|" & mParam("MONTH_NAME_FROM") & " " & mParam("YEAR_FROM") & space$(2) & "ถึง" & space$(2) & mParam("MONTH_NAME_TO") & " " & mParam("YEAR_TO") & "|วันที่พิมพ์ :" & space$(2) & Left$(mParam("DATETIME"), 16) & VSP_NEW_LINE
   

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

Private Sub SET_FormatPage()
On Error GoTo ErrHandle

   With mVSP
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 500 'G_MARGINLEFT
      .MarginRight = 500 'G_MARGINRIGHT
      .PaperSize = pprA4
      .Orientation = orLandscape
      .TableBorder = tbNone
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_FORMATPAGE")
   err.Raise gErrhandler.LastErrNo, "SET_FORMATPAGE", gErrhandler.LastErrMsg
End Sub

