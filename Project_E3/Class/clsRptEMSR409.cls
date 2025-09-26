VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR409"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSR409"
Private Const REPORT_NAME As String = "รายงานประเภทการซ่อมรายเครื่องจักรกล"
Private Const SCREEN_ID As String = "EMSR409"

Private Const CONST_FORMAT_HEADER = "^15|^10|^15|^13|^13|^18|^16" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "<15|^10|<15|^13|^13|^18|>16" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<30|^35|>35" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT = "<13|<87" & VSP_NEW_LINE

Private mBudgetEquipTypeDesc As String

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean

Private curY As Double
Private mAGrd As CGrdArray
Private mCol() As Long

Private lngStartCurrentX As Double
Private lngStartCurrentY As Double

Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean

Private Const C_COLUMN = 13
Private Const REPAIR_REQ_ID = 0
Private Const REPAIR_TYPE_ID = 1
Private Const REPAIR_TYPE_CODE = 2
Private Const REPAIR_TYPE_NAME = 3
Private Const ORG_ID = 4
Private Const ORG_CODE_SCODE = 5
Private Const ORG_NAME = 6
Private Const DOC_NO = 7
Private Const in_REPAIR_DATE = 8
Private Const OUT_REPAIR_DATE = 9
Private Const DOH_ID = 10
Private Const DOH_NO = 11
Private Const SUM_AMOUNT = 12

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
   Else
      sCaption1 = "ศูนย์เครื่องจักรกล|" & mParam("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_FROM") & "  ถึง " & mParam("ORG_FULLCODE_TO") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_TO") & VSP_NEW_LINE
   End If
     
   Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
   
   If mParam("EQ_TYPE_CODE_FROM") <> "" Then
      If mParam("EQ_TYPE_CODE_TO") <> "" Then
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักรกล : " & mParam("EQ_TYPE_CODE_FROM") & "  " & mParam("EQ_TYPE_NAME_FROM") & " ถึง " & mParam("EQ_TYPE_CODE_TO") & "  " & mParam("EQ_TYPE_NAME_TO"), mCol, , , , , , True)
      Else
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักรกล : " & mParam("EQ_TYPE_CODE_FROM") & "  " & mParam("EQ_TYPE_NAME_FROM"), mCol, , , , , , True)
      End If
   End If
   
   If Len(mParam("REPAIR_TYPE_ID")) > 0 Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|ประเภทการซ่อม " & mParam("REPAIR_TYPE_CODE") & " - " & mParam("REPAIR_TYPE_NAME") & "|" & VSP_NEW_LINE, mCol, , , , , , True)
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
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 300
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
   mVSP.FontSize = 12
   mVSP.FontBold = False
   
   tmpstr = "ประเภทการซ่อม|หน่วยงาน|เลขที่ พ.6-01|วันที่เข้าซ่อม|วันที่ซ่อมเสร็จ|หมายเลขเครื่องจักรกล|ค่าใช้จ่าย" & VSP_NEW_LINE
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

Private Function GetData(Optional errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RecordCount As Long
Dim i As Long
Dim pData() As String
Dim strprint As String

Dim in_ORG_FULLCODE_FROM As String
Dim in_ORG_FULLCODE_TO As String
Dim IN_EQ_TYPE_CODE_FROM As String
Dim IN_EQ_TYPE_CODE_TO As String
Dim in_DOH_NO As String

Dim out_REPAIR_REQ_ID As String
Dim out_REPAIR_TYPE_ID As String
Dim out_REPAIR_TYPE_CODE As String
Dim out_REPAIR_TYPE_NAME  As String
Dim out_ORG_ID As String
Dim out_ORG_CODE_SCODE As String
Dim out_ORG_NAME As String
Dim out_DOC_NO As String
Dim out_in_repair_date As String
Dim out_OUT_REPAIR_DATE As String
Dim out_DOH_ID As String
Dim out_doh_no  As String
Dim out_SUM_AMOUNT As String

Dim lng_REPAIR_REQ_ID As Long
Dim lng_REPAIR_TYPE_ID As Long
Dim lng_REPAIR_TYPE_CODE As Long
Dim lng_REPAIR_TYPE_NAME As Long
Dim lng_ORG_ID As Long
Dim lng_ORG_CODE_SCODE As Long
Dim lng_ORG_NAME As Long
Dim lng_DOC_NO  As Long
Dim lng_in_repair_date As Long
Dim lng_OUT_REPAIR_DATE As Long
Dim lng_DOH_ID As Long
Dim lng_doh_no As Long
Dim lng_SUM_AMOUNT As Long

Dim blnEOF As Boolean

   GetData = False


   in_ORG_FULLCODE_FROM = Trim$(mParam("ORG_FULLCODE_FROM"))
   in_ORG_FULLCODE_TO = Trim$(mParam("ORG_FULLCODE_TO"))
   in_DOH_NO = Trim$(mParam("DOH_NO"))
   IN_EQ_TYPE_CODE_FROM = Trim$(mParam("EQ_TYPE_CODE_FROM"))
   IN_EQ_TYPE_CODE_TO = Trim$(mParam("EQ_TYPE_CODE_TO"))
   
   in_DOH_NO = Replace(in_DOH_NO, "-", "")
   in_ORG_FULLCODE_FROM = Replace(in_ORG_FULLCODE_FROM, "-", "")
   in_ORG_FULLCODE_TO = Replace(in_ORG_FULLCODE_TO, "-", "")
   
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If in_ORG_FULLCODE_FROM <> "" And Trim$(mParam("ORG_FULLCODE_FROM")) <> gConstOrgAddressFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_FROM", in_ORG_FULLCODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If in_ORG_FULLCODE_TO <> "" And Trim$(mParam("ORG_FULLCODE_TO")) <> gConstOrgAddressFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_TO", in_ORG_FULLCODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DATE_FROM", DateDMY2YMD(mParam("DATE_FROM"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DATE_TO", DateDMY2YMD(mParam("DATE_TO"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REPAIR_TYPE_ID", mParam("REPAIR_TYPE_ID")) Then GoTo BEFORE_EXIT
   
   If IN_EQ_TYPE_CODE_FROM <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_FROM", IN_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If IN_EQ_TYPE_CODE_TO <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", IN_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If in_DOH_NO <> "" And Trim(mParam("DOH_NO")) <> gConstMachineFormat9 And Trim(mParam("DOH_NO")) <> gConstMachineFormat8 Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", in_DOH_NO) Then GoTo BEFORE_EXIT
   End If
  
   If Not CallService(gSASc, "E4_RepEMSR409", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   out_REPAIR_REQ_ID = SASDGetValue(gSASc, rcode, "REPAIR_REQ_ID")
   out_REPAIR_TYPE_ID = SASDGetValue(gSASc, rcode, "REPAIR_TYPE_ID")
   out_REPAIR_TYPE_CODE = SASDGetValue(gSASc, rcode, "REPAIR_TYPE_CODE")
   out_REPAIR_TYPE_NAME = SASDGetValue(gSASc, rcode, "REPAIR_TYPE_NAME")
   out_ORG_ID = SASDGetValue(gSASc, rcode, "ORG_ID")
   out_ORG_CODE_SCODE = SASDGetValue(gSASc, rcode, "ORG_CODE_SCODE")
   out_ORG_NAME = SASDGetValue(gSASc, rcode, "ORG_NAME")
   out_DOC_NO = SASDGetValue(gSASc, rcode, "REPAIR_REQ_DOC_NO")
   out_in_repair_date = SASDGetValue(gSASc, rcode, "IN_REPAIR_DATE")
   out_OUT_REPAIR_DATE = SASDGetValue(gSASc, rcode, "OUT_REPAIR_DATE")
   out_DOH_ID = SASDGetValue(gSASc, rcode, "DOH_ID")
   out_doh_no = SASDGetValue(gSASc, rcode, "DOH_NO")
   out_SUM_AMOUNT = SASDGetValue(gSASc, rcode, "SUM_AMOUNT")

   lng_REPAIR_REQ_ID = 1
   lng_REPAIR_TYPE_ID = 1
   lng_REPAIR_TYPE_CODE = 1
   lng_REPAIR_TYPE_NAME = 1
   lng_ORG_ID = 1
   lng_ORG_CODE_SCODE = 1
   lng_ORG_NAME = 1
   lng_DOC_NO = 1
   lng_in_repair_date = 1
   lng_OUT_REPAIR_DATE = 1
   lng_DOH_ID = 1
   lng_doh_no = 1
   lng_SUM_AMOUNT = 1

   RecordCount = val(gSASc.SASDGetValue(rcode, ROW_COUNT))
   
   If RecordCount > 0 Then
      ReDim pData(0 To C_COLUMN - 1)
   End If
   
   For i = 1 To RecordCount
      pData(REPAIR_REQ_ID) = Trim$(GetParam(out_REPAIR_REQ_ID, lng_REPAIR_REQ_ID, blnEOF))
      pData(REPAIR_TYPE_ID) = Trim$(GetParam(out_REPAIR_TYPE_ID, lng_REPAIR_TYPE_ID, blnEOF))
      pData(REPAIR_TYPE_CODE) = Trim$(GetParam(out_REPAIR_TYPE_CODE, lng_REPAIR_TYPE_CODE, blnEOF))
      pData(REPAIR_TYPE_NAME) = Trim$(GetParam(out_REPAIR_TYPE_NAME, lng_REPAIR_TYPE_NAME, blnEOF))
      pData(ORG_ID) = Trim$(GetParam(out_ORG_ID, lng_ORG_ID, blnEOF))
      pData(ORG_CODE_SCODE) = Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF))
      pData(ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(DOC_NO) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      pData(in_REPAIR_DATE) = Trim$(GetParam(out_in_repair_date, lng_in_repair_date, blnEOF))
      pData(OUT_REPAIR_DATE) = Trim$(GetParam(out_OUT_REPAIR_DATE, lng_OUT_REPAIR_DATE, blnEOF))
      pData(DOH_ID) = Trim$(GetParam(out_DOH_ID, lng_DOH_ID, blnEOF))
      pData(DOH_NO) = Trim$(GetParam(out_doh_no, lng_doh_no, blnEOF))
      pData(SUM_AMOUNT) = Trim$(GetParam(out_SUM_AMOUNT, lng_SUM_AMOUNT, blnEOF))
      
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

Private Function Preview_Report(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim RecordCount As Long
Dim tmpstr As String
Dim i As Long
Dim NowTypeCode As String
Dim NextTypeCode As String
Dim pSumAmt As Double

   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 12
   mVSP.FontBold = G_FONTBOLDDETAIL

   mVSP.TableBorder = tbNone
   
   
      For i = 1 To mAGrd.ItemCount
         
         NowTypeCode = mAGrd.data(i, REPAIR_TYPE_CODE)
         If NextTypeCode <> NowTypeCode Then
            If i <> 1 Then
               Call mVSP.DrawLine(mVSP.MarginLeft + mCol(5), mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิด
               tmpstr = "|||||รวม|" & Format(pSumAmt, "#,##0.00") & VSP_NEW_LINE
               
               Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL, tmpstr, mVSP.PageHeight - (mVSP.MarginBottom + 300))
               
               Call mVSP.AddTable(CONST_FORMAT_DETAIL, "", tmpstr, mCol(), , , , , , True)
               Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิด
            End If
            tmpstr = aPipe(mAGrd.data(i, REPAIR_TYPE_CODE) & " - " & mAGrd.data(i, REPAIR_TYPE_NAME))
            tmpstr = tmpstr & aPipe(Format_OrgAddress(mAGrd.data(i, ORG_CODE_SCODE)))
            tmpstr = tmpstr & aPipe(mAGrd.data(i, DOC_NO))
            tmpstr = tmpstr & aPipe(UserDateToThai(mAGrd.data(i, in_REPAIR_DATE)))
            tmpstr = tmpstr & aPipe(UserDateToThai(mAGrd.data(i, OUT_REPAIR_DATE)))
            tmpstr = tmpstr & aPipe(Format_Machine(mAGrd.data(i, DOH_NO)))
            tmpstr = tmpstr & Format(mAGrd.data(i, SUM_AMOUNT), "#,##0.00") & VSP_NEW_LINE
            
            Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL, tmpstr, mVSP.PageHeight - (mVSP.MarginBottom + 300))
            
            Call mVSP.AddTable(CONST_FORMAT_DETAIL, "", tmpstr, mCol(), , , , , , True)
            
            pSumAmt = pSumAmt + val(mAGrd.data(i, SUM_AMOUNT))
            NextTypeCode = NowTypeCode
            
         Else
            tmpstr = "|"
            tmpstr = tmpstr & aPipe(Format_OrgAddress(mAGrd.data(i, ORG_CODE_SCODE)))
            tmpstr = tmpstr & aPipe(mAGrd.data(i, DOC_NO))
            tmpstr = tmpstr & aPipe(UserDateToThai(mAGrd.data(i, in_REPAIR_DATE)))
            tmpstr = tmpstr & aPipe(UserDateToThai(mAGrd.data(i, OUT_REPAIR_DATE)))
            tmpstr = tmpstr & aPipe(Format_Machine(mAGrd.data(i, DOH_NO)))
            tmpstr = tmpstr & Format(mAGrd.data(i, SUM_AMOUNT), "#,##0.00") & VSP_NEW_LINE
            
            Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL, tmpstr, mVSP.PageHeight - (mVSP.MarginBottom + 300))
            
            Call mVSP.AddTable(CONST_FORMAT_DETAIL, "", tmpstr, mCol(), , , , , , True)
            pSumAmt = pSumAmt + val(mAGrd.data(i, SUM_AMOUNT))
         End If
      Next i
      
      tmpstr = "|||||รวม|" & Format(pSumAmt, "#,##0.00") & VSP_NEW_LINE
      Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL, tmpstr, mVSP.PageHeight - (mVSP.MarginBottom + 300))
      
      Call mVSP.DrawLine(mVSP.MarginLeft + mCol(5), mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิด
      Call mVSP.AddTable(CONST_FORMAT_DETAIL, "", tmpstr, mCol(), , , , , , True)
      Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิด
      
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
         pData = Format$(aData, pformat)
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

