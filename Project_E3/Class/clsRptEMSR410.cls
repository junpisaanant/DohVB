VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR410"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSR410"
Private Const REPORT_NAME As String = "รายงานสรุปค่าใช้จ่ายในการบริหารเครื่องจักรกล"
Private Const SCREEN_ID As String = "EMSR410"
Private Const CONST_FORMAT_HEADER = "^15|^7|^7|^7|^7|^7|^7|^7|^7|^7|^7|^7|^7|^8" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "<15|>7|>7|>7|>7|>7|>7|>7|>7|>7|>7|>7|>7|>8" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<30|^35|>35" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT = "<8|<92" & VSP_NEW_LINE
Private mBudgetEquipTypeDesc As String
Private lngStartCurrentX As Double
Private lngStartCurrentY As Double
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private curY As Double
Private mAGrd As CGrdArray
Private mCol() As Long
Private Const C_COLUMN = 16
Private Const ORG_ID = 0
Private Const ORG_CODE_SCODE = 1
Private Const ORG_NAME = 2
Private Const MAJOR_SERVICE = 3
Private Const MAJOR_PART = 4
Private Const REPAIR_SERVICE = 5
Private Const REPAIR_PART = 6
Private Const LUBRICATE = 7
Private Const C_BATTERY = 8
Private Const MISC = 9
Private Const FILTER = 10
Private Const WHEEL = 11
Private Const BLADE = 12
Private Const COMPONENT = 13
Private Const EMERGENCY = 14
Private Const C_TOTAL = 15
Private mblLastPage As Boolean
Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   Set mAGrd = New CGrdArray
   Call mAGrd.init(C_COLUMN)
   
    mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Set mAGrd = Nothing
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

Private Sub ClearParam()
On Error GoTo ErrHandle
    Dim i As Integer
    For i = 1 To mParam.count
        mParam.Remove 1
    Next i
    Set mParam = Nothing
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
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
   If Trim(mParam("ORG_FULLCODE_TO")) = "" Or Trim(mParam("ORG_FULLCODE_TO")) = gConstOrgAddressFormat Then
      sCaption1 = "ศูนย์เครื่องจักรกล|" & mParam("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_FROM") & VSP_NEW_LINE
      Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
   ElseIf Trim(mParam("ORG_FULLCODE_FROM")) = "" Or Trim(mParam("ORG_FULLCODE_FROM")) = gConstOrgAddressFormat Then
      sCaption1 = "ศูนย์เครื่องจักรกล|" & mParam("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_FROM") & "  ถึง " & mParam("ORG_FULLCODE_TO") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_TO") & VSP_NEW_LINE
      Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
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


Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pcol() As Long
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim mb As Long
Dim strprint  As String
   tb = mVSP.TableBorder
   fz = mVSP.FontSize
   fb = mVSP.FontBold
   mb = mVSP.MarginBottom
   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.FontSize = G_FONTSIZEBOTTOM
   mVSP.FontBold = G_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 100
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.currentX = XX
   mVSP.currentY = yy
   
   mVSP.MarginBottom = mb
   mVSP.TableBorder = tb
   mVSP.FontSize = fz
   mVSP.FontBold = fb
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub



Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim tmpstr As String
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   
   mVSP.TableBorder = tbAll
   mVSP.FontSize = 10
   mVSP.FontBold = False
   
   tmpstr = "ศูนย์เครื่องจักรกล|ค่าจ้างซ่อม" & vbCrLf & "ปรับปรุงสภาพ|อุปกรณ์ซ่อม" & vbCrLf & "ปรับปรุงสภาพ|ค่าจ้างซ่อม|อุปกรณ์ซ่อมบำรุง|"
   tmpstr = tmpstr & "ค่าน้ำมันหล่อลื่น|แบตเตอรี่|ของใช้ในโรงงาน|ไส้กรอง|ยาง|ใบมีด|ชิ้นส่วนประกอบ" & vbCrLf & "ซ่อมบำรุง|ซ่อมเร่งด่วน|รวม" & VSP_NEW_LINE
   Call mVSP.AddTable(CONST_FORMAT_HEADER, "", tmpstr, mCol(), , , , , , True)
   
   curY = mVSP.currentY
      
   mVSP.FontBold = fb
   mVSP.FontSize = fz
   mVSP.TableBorder = tb

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeadTable", gErrhandler.LastErrMsg
End Sub

Private Function GetData(Optional errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RecordCount As Long
Dim i As Long
Dim pData() As String
Dim strprint As String

Dim out_ORG_ID As String
Dim out_ORG_CODE_SCODE As String
Dim out_ORG_NAME As String
Dim out_major_service  As String
Dim out_major_part As String
Dim out_repair_service As String
Dim out_repair_part As String
Dim out_lubricate As String
Dim out_misc As String
Dim out_filter As String
Dim out_wheel As String
Dim out_blade As String
Dim out_component As String
Dim out_emergency As String
Dim out_total As String
Dim out_battery As String

Dim lng_ORG_ID As Long
Dim lng_ORG_CODE_SCODE As Long
Dim lng_ORG_NAME As Long
Dim lng_major_service  As Long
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

Dim blnEOF As Boolean
Dim in_ORG_FULLCODE_FROM As String
Dim in_ORG_FULLCODE_TO As String
   
   GetData = False

   pSASD = gSASc.SASDAlloc
   in_ORG_FULLCODE_FROM = Trim$(mParam("ORG_FULLCODE_FROM"))
   in_ORG_FULLCODE_TO = Trim$(mParam("ORG_FULLCODE_TO"))
   in_ORG_FULLCODE_FROM = Replace(in_ORG_FULLCODE_FROM, "-", "")
   in_ORG_FULLCODE_TO = Replace(in_ORG_FULLCODE_TO, "-", "")
      
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If in_ORG_FULLCODE_FROM <> "" And Trim$(mParam("ORG_FULLCODE_FROM")) <> gConstOrgAddressFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_FROM", in_ORG_FULLCODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If in_ORG_FULLCODE_TO <> "" And Trim$(mParam("ORG_FULLCODE_TO")) <> gConstOrgAddressFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_TO", in_ORG_FULLCODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH_FROM", mParam("YEAR_MONTH_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH_TO", mParam("YEAR_MONTH_TO")) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E4_RepEMSR410", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   
   out_ORG_ID = SASDGetValue(gSASc, rcode, "ORG_ID")
   out_ORG_CODE_SCODE = SASDGetValue(gSASc, rcode, "ORG_FULLCODE")
   out_ORG_NAME = SASDGetValue(gSASc, rcode, "ORG_NAME")
   out_major_service = SASDGetValue(gSASc, rcode, "MAJOR_SERVICE")
   out_major_part = SASDGetValue(gSASc, rcode, "MAJOR_PART")
   out_repair_service = SASDGetValue(gSASc, rcode, "REPAIR_SERVICE")
   out_repair_part = SASDGetValue(gSASc, rcode, "REPAIR_PART")
   out_lubricate = SASDGetValue(gSASc, rcode, "LUBRICATE")
   out_misc = SASDGetValue(gSASc, rcode, "MISC")
   out_filter = SASDGetValue(gSASc, rcode, "FILTER")
   out_wheel = SASDGetValue(gSASc, rcode, "WHEEL")
   out_blade = SASDGetValue(gSASc, rcode, "BLADE")
   out_total = SASDGetValue(gSASc, rcode, "TOTAL")
   out_battery = SASDGetValue(gSASc, rcode, "BATTERY")
   out_component = SASDGetValue(gSASc, rcode, "COMPONENT")
   out_emergency = SASDGetValue(gSASc, rcode, "EMERGENCY")
      
   RecordCount = val(gSASc.SASDGetValue(rcode, ROW_COUNT))
   If RecordCount > 0 Then
      ReDim pData(0 To C_COLUMN - 1)
   End If
   
   lng_ORG_ID = 1
   lng_ORG_CODE_SCODE = 1
   lng_ORG_NAME = 1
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
   For i = 1 To RecordCount
      pData(ORG_ID) = Trim$(GetParam(out_ORG_ID, lng_ORG_ID, blnEOF))
      pData(ORG_CODE_SCODE) = Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF))
      pData(ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(MAJOR_SERVICE) = Trim$(GetParam(out_major_service, lng_major_service, blnEOF))
      pData(MAJOR_PART) = Trim$(GetParam(out_major_part, lng_major_part, blnEOF))
      pData(REPAIR_SERVICE) = Trim$(GetParam(out_repair_service, lng_repair_service, blnEOF))
      pData(REPAIR_PART) = Trim$(GetParam(out_repair_part, lng_repair_part, blnEOF))
      pData(LUBRICATE) = Trim$(GetParam(out_lubricate, lng_lubricate, blnEOF))
      pData(MISC) = Trim$(GetParam(out_misc, lng_misc, blnEOF))
      pData(FILTER) = Trim$(GetParam(out_filter, lng_filter, blnEOF))
      pData(WHEEL) = Trim$(GetParam(out_wheel, lng_wheel, blnEOF))
      pData(BLADE) = Trim$(GetParam(out_blade, lng_blade, blnEOF))
      pData(C_TOTAL) = Trim$(GetParam(out_total, lng_total, blnEOF))
      pData(C_BATTERY) = Trim$(GetParam(out_battery, lng_battery, blnEOF))
      pData(COMPONENT) = Trim$(GetParam(out_component, lng_component, blnEOF))
      pData(EMERGENCY) = Trim$(GetParam(out_emergency, lng_emergency, blnEOF))
      Call mAGrd.Add(pData)
   Next
   
   GetData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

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

Private Function Preview_Report(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim RecordCount As Long
Dim tmpstr As String
Dim i As Long

   
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 10 '12
   mVSP.FontBold = G_FONTBOLDDETAIL

   mVSP.TableBorder = tbNone
   
   For i = 1 To mAGrd.ItemCount
   
      tmpstr = aPipe(Format_OrgAddress(mAGrd.data(i, ORG_CODE_SCODE)) & space$(2) & mAGrd.data(i, ORG_NAME))
      tmpstr = tmpstr & aPipe(mAGrd.data(i, MAJOR_SERVICE), "#,##0.00")
      tmpstr = tmpstr & aPipe(mAGrd.data(i, MAJOR_PART), "#,##0.00")
      tmpstr = tmpstr & aPipe(mAGrd.data(i, REPAIR_SERVICE), "#,##0.00")
      tmpstr = tmpstr & aPipe(mAGrd.data(i, REPAIR_PART), "#,##0.00")
      tmpstr = tmpstr & aPipe(mAGrd.data(i, LUBRICATE), "#,##0.00")
      tmpstr = tmpstr & aPipe(mAGrd.data(i, C_BATTERY), "#,##0.00")
      tmpstr = tmpstr & aPipe(mAGrd.data(i, MISC), "#,##0.00")
      tmpstr = tmpstr & aPipe(mAGrd.data(i, FILTER), "#,##0.00")
      tmpstr = tmpstr & aPipe(mAGrd.data(i, WHEEL), "#,##0.00")
      tmpstr = tmpstr & aPipe(mAGrd.data(i, BLADE), "#,##0.00")
      tmpstr = tmpstr & aPipe(mAGrd.data(i, COMPONENT), "#,##0.00")
      tmpstr = tmpstr & aPipe(mAGrd.data(i, EMERGENCY), "#,##0.00")
      tmpstr = tmpstr & Format$(val(mAGrd.data(i, C_TOTAL)), "#,##0.00") & VSP_NEW_LINE
      
      Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL, tmpstr, mVSP.PageHeight - (mVSP.MarginBottom + 100))
      
      Call mVSP.AddTable_MAdj(CONST_FORMAT_DETAIL, tmpstr, mCol(), "0.95|0|0|0|0|0|0|0|0|0|0|0|0|0")
   Next i
   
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

Private Function aPipe(aData As Variant, Optional pformat As String) As String
On Error GoTo ErrHandle
Dim pData As String
      If pformat <> "" Then
         pData = Format$(val(aData), pformat)
      Else
         pData = aData
      End If
      aPipe = pData & "|"
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "aPipe")
   err.Raise gErrhandler.LastErrNo, "aPipe", gErrhandler.LastErrMsg
End Function


