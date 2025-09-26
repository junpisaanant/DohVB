VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR414"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSR414"
Private Const REPORT_NAME As String = "รายงานแสดงการใช้อะไหล่และข้อมูลเลขมิเตอร์"
Private Const SCREEN_ID As String = "EMSR414"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean

Private mCol() As Long

Private mBudgetEquipTypeDesc As String

Private lngStartCurrentX As Double
Private lngStartCurrentY As Double

Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean

Private Const C_ORG_CODE = 0
Private Const C_ORG_NAME = 1
Private Const C_DOH_NO = 2
Private Const C_DOC_NO = 3
Private Const C_DOC_DATE = 4
Private Const C_IN_REPAIR_DATE = 5
Private Const C_IN_METER = 6
Private Const C_PART_MAKE_CODE = 7
Private Const C_PART_MAKE_NAME = 8
Private Const C_PART_CODE = 9
Private Const C_PART_NAME = 10
Private Const C_EQ_SYSTEM_CODE = 11
Private Const C_COLUMN = 12

Private Type mDataType
   Org_Code As String
   ORG_NAME As String
   DOH_NO As String
   DOC_NO As String
   DOC_DATE As String
   in_REPAIR_DATE As String
   in_METER As String
   PART_MAKE_CODE As String
   PART_MAKE_NAME As String
   PART_CODE As String
   PART_NAME As String
   EQ_SYSTEM_CODE As String
End Type

Private mReport As mDataType
  
Private Const CONST_FORMAT_TABLE = "^16|^12|^11|^8|^8|^13|^7|^6|^13|^21" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_DETAIL = "<16|^12|<11|^8|^8|>13|^6|^6|<13|<21" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT = "<20|^60|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<30|^35|>35" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT = "<9|<91" & VSP_NEW_LINE

Private mPreviousDohNO As String
Private mPreviousFULLORG As String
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


Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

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

Private Function Preview_Report(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim pData() As String
   Dim count As Long
   
   Dim in_BUDGET_EQUIP_TYPE As String
   Dim in_rent_org_id As String
   Dim in_date_from As String
   Dim in_date_to As String
   Dim in_in_meter_from As String
   Dim in_in_meter_to As String
   Dim in_DOH_NO As String
   Dim in_EQ_TYPE_CODE As String
   Dim in_EQ_MAKE_CODE As String
   Dim in_EQ_MODEL_CODE As String
   Dim in_part_make_code As String
   Dim in_part_code As String
   Dim in_EQ_SYSTEM_ID As String
   Dim in_ORG_FULLCODE_FROM As String
   Dim in_ORG_FULLCODE_TO As String
   
   Dim out_Org_Code As String
   Dim out_ORG_NAME As String
   Dim out_doh_no As String
   Dim out_DOC_NO As String
   Dim out_doc_date As String
   Dim out_in_repair_date As String
   Dim out_in_meter As String
   Dim out_part_make_code As String
   Dim out_part_make_name As String
   Dim out_PART_CODE As String
   Dim out_PART_NAME As String
   Dim out_EQ_SYSTEM_CODE As String
   
   Dim lng_Org_Code As Long
   Dim lng_ORG_NAME As Long
   Dim lng_doh_no As Long
   Dim lng_DOC_NO As Long
   Dim lng_doc_date As Long
   Dim lng_in_repair_date As Long
   Dim lng_in_meter As Long
   Dim lng_part_make_code As Long
   Dim lng_part_make_name As Long
   Dim lng_PART_CODE As Long
   Dim lng_PART_NAME As Long
   Dim lng_EQ_SYSTEM_CODE As Long
   
   
   Dim out_row_count As String
   Dim blnEOF As Boolean
   
   Preview_Report = False
   
   in_BUDGET_EQUIP_TYPE = Trim$(mParam("BUDGET_EQUIP_TYPE"))
   in_date_from = mParam("DATE_FROM")
   in_date_to = mParam("DATE_TO")
   in_in_meter_from = mParam("IN_METER_FROM")
   in_in_meter_to = mParam("IN_METER_TO")
   in_EQ_TYPE_CODE = mParam("EQ_TYPE_CODE")
   in_EQ_MAKE_CODE = mParam("EQ_MAKE_CODE")
   in_part_make_code = mParam("PART_MAKE_CODE")
   in_part_code = mParam("PART_CODE")
   in_ORG_FULLCODE_FROM = Trim$(mParam("ORG_FULLCODE_FROM"))
   in_ORG_FULLCODE_TO = Trim$(mParam("ORG_FULLCODE_TO"))
   in_DOH_NO = Trim$(mParam("DOH_NO"))
   in_EQ_SYSTEM_ID = mParam("EQ_SYSTEM_ID")

   in_DOH_NO = Replace(in_DOH_NO, "-", "")
   in_ORG_FULLCODE_FROM = Replace(in_ORG_FULLCODE_FROM, "-", "")
   in_ORG_FULLCODE_TO = Replace(in_ORG_FULLCODE_TO, "-", "")
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(in_BUDGET_EQUIP_TYPE)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(in_date_from)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "DATE_FROM", DateDMY2YMD(in_date_from)) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_date_to)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "DATE_TO", DateDMY2YMD(in_date_to)) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_in_meter_from)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "IN_METER_FROM", in_in_meter_from) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_in_meter_to)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "IN_METER_TO", in_in_meter_to) Then GoTo BEFORE_EXIT
   End If
   
   If in_DOH_NO <> "" And Trim(mParam("DOH_NO")) <> gConstMachineFormat9 And Trim(mParam("DOH_NO")) <> gConstMachineFormat8 Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", in_DOH_NO) Then GoTo BEFORE_EXIT
   End If
  
   If Len(Trim$(in_EQ_TYPE_CODE)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", in_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_EQ_MAKE_CODE)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", in_EQ_MAKE_CODE) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_part_make_code)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "PART_MAKE_CODE", in_part_make_code) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_part_code)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "PART_CODE", in_part_code) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_EQ_SYSTEM_ID)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_SYSTEM_ID", in_EQ_SYSTEM_ID) Then GoTo BEFORE_EXIT
   End If
   
   If in_ORG_FULLCODE_FROM <> "" And Trim$(mParam("ORG_FULLCODE_FROM")) <> gConstOrgAddressFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_FROM", in_ORG_FULLCODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If in_ORG_FULLCODE_TO <> "" And Trim$(mParam("ORG_FULLCODE_TO")) <> gConstOrgAddressFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_TO", in_ORG_FULLCODE_TO) Then GoTo BEFORE_EXIT
   End If
      
   If Not CallService(gSASc, "E4_RepEMSR414", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

      out_Org_Code = gSASc.SASDGetValue(rcode, "ORG_FULLCODE")
      out_ORG_NAME = gSASc.SASDGetValue(rcode, "ORG_NAME")
      out_doh_no = gSASc.SASDGetValue(rcode, "DOH_NO")
      out_DOC_NO = gSASc.SASDGetValue(rcode, "DOC_NO")
      out_doc_date = gSASc.SASDGetValue(rcode, "DOC_DATE")
      out_in_repair_date = gSASc.SASDGetValue(rcode, "IN_REPAIR_DATE")
      out_in_meter = gSASc.SASDGetValue(rcode, "IN_METER_T")
      out_part_make_code = gSASc.SASDGetValue(rcode, "PART_MAKE_CODE")
      out_part_make_name = gSASc.SASDGetValue(rcode, "PART_MAKE_NAME")
      out_PART_CODE = gSASc.SASDGetValue(rcode, "PART_CODE")
      out_PART_NAME = gSASc.SASDGetValue(rcode, "PART_NAME")
      out_EQ_SYSTEM_CODE = SASDGetValue(gSASc, rcode, "EQ_SYSTEM_CODE")
      
      out_row_count = val(gSASc.SASDGetValue(rcode, "ROW_COUNT"))
      ReDim pData(C_COLUMN - 1) As String
      
      Call SET_FormatPage
      mVSP.newlineSymbol = VSP_NEW_LINE
      mVSP.TableSep = VSP_TABLE_SEP
      mVSP.StartDoc
      mVSP.FontName = G_FONTNAMEDETAIL
      mVSP.FontSize = 10
      mVSP.FontBold = G_FONTBOLDDETAIL
      
      lng_Org_Code = 1
      lng_ORG_NAME = 1
      lng_doh_no = 1
      lng_DOC_NO = 1
      lng_doc_date = 1
      lng_in_repair_date = 1
      lng_in_meter = 1
      lng_part_make_code = 1
      lng_part_make_name = 1
      lng_PART_CODE = 1
      lng_PART_NAME = 1
      lng_EQ_SYSTEM_CODE = 1
      
      
      For count = 1 To out_row_count
         pData(C_ORG_CODE) = GetParam(out_Org_Code, lng_Org_Code, blnEOF)
         pData(C_ORG_NAME) = GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF)
         pData(C_DOH_NO) = GetParam(out_doh_no, lng_doh_no, blnEOF)
         pData(C_DOC_NO) = GetParam(out_DOC_NO, lng_DOC_NO, blnEOF)
         pData(C_DOC_DATE) = GetParam(out_doc_date, lng_doc_date, blnEOF)
         pData(C_IN_REPAIR_DATE) = GetParam(out_in_repair_date, lng_in_repair_date, blnEOF)
         pData(C_IN_METER) = GetParam(out_in_meter, lng_in_meter, blnEOF)
         pData(C_PART_MAKE_CODE) = GetParam(out_part_make_code, lng_part_make_code, blnEOF)
         pData(C_PART_MAKE_NAME) = GetParam(out_part_make_name, lng_part_make_name, blnEOF)
         pData(C_PART_CODE) = GetParam(out_PART_CODE, lng_PART_CODE, blnEOF)
         pData(C_PART_NAME) = GetParam(out_PART_NAME, lng_PART_NAME, blnEOF)
         pData(C_EQ_SYSTEM_CODE) = GetParam(out_EQ_SYSTEM_CODE, lng_EQ_SYSTEM_CODE, blnEOF)
         
         If pData(C_ORG_CODE) <> "" Then
            pData(C_ORG_CODE) = Format_OrgAddress(pData(C_ORG_CODE))
            pData(C_ORG_CODE) = pData(C_ORG_CODE) & ":" & pData(C_ORG_NAME)
         End If
         
         Call GetData(pData)
         Call PrintDetail(count)
      
      Next count
'      Call PrintFooter
      mblLastPage = True
      mVSP.EndDoc
      
      Call PrintOverlayPageNo(mVSP)
      
      Preview_Report = True
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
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
   If Len(mParam("DATE_FROM")) > 0 And Len(mParam("DATE_TO")) > 0 Then
      sCaption2 = mBudgetEquipTypeDesc & "|วันที่" & space$(2) & mParam("DATE_FROM") & space$(2) & "ถึง" & space$(2) & mParam("DATE_TO") & "|วันที่พิมพ์ :" & space$(2) & Left$(mParam("DATETIME"), 16) & VSP_NEW_LINE
   Else
      sCaption2 = mBudgetEquipTypeDesc & "||วันที่พิมพ์ :" & space$(2) & Left$(mParam("DATETIME"), 16) & VSP_NEW_LINE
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
   .TableBorder = tbNone
   .FontSize = 12
   .FontName = G_FONTNAMEHEADER
   .FontBold = G_FONTBOLDHEADER
   
'   sCaption1 = ""
'   If Trim(mParam("ORG_FULLCODE_TO")) = "" Or Trim(mParam("ORG_FULLCODE_TO")) = gConstOrgAddressFormat Then
'      sCaption1 = "ศูนย์เครื่องจักรกล|" & mParam("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_FROM") & ";"
'   Else
'      sCaption1 = "ศูนย์เครื่องจักรกล|" & mParam("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_FROM") & "  ถึง " & mParam("ORG_FULLCODE_TO") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_TO") & ";"
'   End If
'   Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
   
   If Len(mParam("EQ_MAKE_CODE")) > 0 Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสยี่ห้อเครื่องจักรกล : " & mParam("EQ_MAKE_CODE") & " : " & mParam("EQ_MAKE_NAME") & "|" & VSP_NEW_LINE, mCol, , , , , , True)
   End If
   If Len(mParam("EQ_TYPE_CODE")) > 0 Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักรกล : " & mParam("EQ_TYPE_CODE") & " : " & mParam("EQ_TYPE_NAME") & "|" & VSP_NEW_LINE, mCol, , , , , , True)
   End If
   If Len(mParam("DOH_NO")) > 0 Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|หมายเลขเครื่องจักรกล : " & mParam("DOH_NO") & "|" & VSP_NEW_LINE, mCol, , , , , , True)
   End If
   If Len(mParam("PART_MAKE_CODE")) > 0 Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสยี่ห้อพัสดุ : " & mParam("PART_MAKE_CODE") & " : " & mParam("PART_MAKE_NAME") & "|" & VSP_NEW_LINE, mCol, , , , , , True)
   End If
   If Len(mParam("PART_CODE")) > 0 Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|หมายเลขพัสดุ : " & mParam("PART_CODE") & " : " & mParam("PART_NAME") & "|" & VSP_NEW_LINE, mCol, , , , , , True)
   End If
   If Len(mParam("IN_METER_FROM")) > 0 And Len(mParam("IN_METER_TO")) > 0 Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|มิเตอร์ที่เข้าซ่อม จาก : " & mParam("IN_METER_FROM") & " ถึง " & mParam("IN_METER_TO") & "|" & VSP_NEW_LINE, mCol, , , , , , True)
   End If
   If Len(mParam("EQ_MODEL_CODE")) > 0 Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสรุ่นเครื่องจักรกล : " & mParam("EQ_MODEL_CODE") & " : " & mParam("EQ_MODEL_NAME") & "|" & VSP_NEW_LINE, mCol, , , , , , True)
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

Private Sub SET_FormatPage()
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
   Call gErrhandler.LogError(MODULE_NAME, "SET_FORMATPAGE")
   err.Raise gErrhandler.LastErrNo, "SET_FORMATPAGE", gErrhandler.LastErrMsg
End Sub


Private Sub PrintDetail(row As Long)
On Error GoTo ErrHandle

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sDetail As String


   If row = 1 Then
      sDetail = mReport.Org_Code & "|" & mReport.DOH_NO & "|" & mReport.DOC_NO & "|" & mReport.DOC_DATE & "|" & mReport.in_REPAIR_DATE
      sDetail = sDetail & "|" & mReport.in_METER & "|" & mReport.EQ_SYSTEM_CODE & "|" & mReport.PART_MAKE_CODE
      sDetail = sDetail & "|" & mReport.PART_CODE & "|" & mReport.PART_NAME
   Else
      If mPreviousFULLORG = mReport.Org_Code Then
         If mPreviousDohNO = mReport.DOH_NO Then
            sDetail = "||" & mReport.DOC_NO & "|" & mReport.DOC_DATE & "|" & mReport.in_REPAIR_DATE
            sDetail = sDetail & "|" & mReport.in_METER & "|" & mReport.EQ_SYSTEM_CODE & "|" & mReport.PART_MAKE_CODE
            sDetail = sDetail & "|" & mReport.PART_CODE & "|" & mReport.PART_NAME
         Else
            sDetail = "|" & mReport.DOH_NO & "|" & mReport.DOC_NO & "|" & mReport.DOC_DATE & "|" & mReport.in_REPAIR_DATE
            sDetail = sDetail & "|" & mReport.in_METER & "|" & mReport.EQ_SYSTEM_CODE & "|" & mReport.PART_MAKE_CODE
            sDetail = sDetail & "|" & mReport.PART_CODE & "|" & mReport.PART_NAME
         End If
      Else
         sDetail = mReport.Org_Code & "|" & mReport.DOH_NO & "|" & mReport.DOC_NO & "|" & mReport.DOC_DATE & "|" & mReport.in_REPAIR_DATE
         sDetail = sDetail & "|" & mReport.in_METER & "|" & mReport.EQ_SYSTEM_CODE & "|" & mReport.PART_MAKE_CODE
         sDetail = sDetail & "|" & mReport.PART_CODE & "|" & mReport.PART_NAME
      End If
   End If
   
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************

   .FontBold = False
   .FontSize = 12
   .TableBorder = tbNone
   
   
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + 300))
   
   
   Call .AddTable(CONST_FORMAT_TABLE_DETAIL, "", sDetail, mCol, , , , , , True)
   
      
'*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
  
  
   mPreviousDohNO = mReport.DOH_NO
   mPreviousFULLORG = mReport.Org_Code
   
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub
Private Function GetData(pData() As String) As Boolean
On Error GoTo ErrHandle
   GetData = False
   
   If Len(pData(C_DOH_NO)) > 0 Then
      mReport.DOH_NO = Format_Machine(pData(C_DOH_NO))
   Else
      mReport.DOH_NO = ""
   End If
   mReport.Org_Code = pData(C_ORG_CODE)
   mReport.DOC_NO = pData(C_DOC_NO)
   mReport.DOC_DATE = UserDateToThai(pData(C_DOC_DATE))
   mReport.in_REPAIR_DATE = UserDateToThai(pData(C_IN_REPAIR_DATE))
   mReport.in_METER = pData(C_IN_METER)
   mReport.PART_MAKE_CODE = pData(C_PART_MAKE_CODE)
   mReport.PART_MAKE_NAME = pData(C_PART_MAKE_NAME)
   mReport.PART_CODE = pData(C_PART_CODE)
   mReport.PART_NAME = pData(C_PART_NAME)
   mReport.EQ_SYSTEM_CODE = pData(C_EQ_SYSTEM_CODE)
   
   GetData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRecord")
   err.Raise gErrhandler.LastErrNo, "GetRecord", gErrhandler.LastErrMsg
End Function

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



Private Sub PrintHeaderTable()
On Error GoTo ErrHandle

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sCaption1 As String, sCaption2 As String
   sCaption1 = "ศูนย์เครื่องจักรกล|หมายเลขเครื่องจักรกล|เลขที่ใบ พ.6-01|วันที่ พ.6-01|วันที่เข้าซ่อม|มิเตอร์สะสมที่เข้าซ่อม"
   sCaption1 = sCaption1 & "|รหัสระบบ|รหัสยี่ห้อ|หมายเลขพัสดุ|ชื่อพัสดุ" & VSP_NEW_LINE
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   .TableBorder = tbAll
   .FontBold = False
   .FontSize = 12
   mVSP.StartTable
      Call .AddTable(CONST_FORMAT_TABLE, " ", sCaption1, mCol, , , , , , True)
   mVSP.EndTable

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













