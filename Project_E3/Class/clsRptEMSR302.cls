VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR302"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSR302"
Private Const REPORT_NAME As String = "รายงานสรุปใบเบิก-จ่ายอะไหล่"
Private Const SCREEN_ID = "EMSR302"
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
'Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean

Private mBudgetEquipTypeDesc As String

Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean

Private Const C_COL_COUNT = 5
Private Type OutputType
   DOH_NO As String
   DOC_NO As String
   DOC_DATE As String
   EXP_PART As String
   DOC_REF As String
End Type

Private mReport As OutputType
Private mCol() As Long

Private Const CONST_FORMAT_TABLE = "       ^8|^18|^16|^16|^18|^24" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_DETAIL = ">8|<18|<16|^16|>18|<24" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT = "<30|^35|>35" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT = "<20|<80" & VSP_NEW_LINE

Private mblLastPage As Boolean



Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   
   mblnNewPage = True
   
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
   Dim pData As OutputType
   Dim row As Long
   Dim dblTotal As Double
   
   Dim in_ORG_ID As String
   
   Dim in_FROM_ORG_ID As String
   Dim in_TO_ORG_ID As String
   Dim in_FROM_EQ_TYPE_CODE As String
   Dim in_TO_EQ_TYPE_CODE As String
   Dim in_BUDGET_EQUIP_TYPE As String
   Dim in_DOH_NO As String
   Dim in_DOC_NO As String
   Dim in_start_doc_date As String
   Dim in_end_doc_date As String
   Dim in_FLAG_FOR_JOB As String
   
   
   Dim out_doh_no As String
   Dim out_DOC_NO As String
   Dim out_doc_date As String
   Dim out_exp_part As String
   Dim out_doc_ref As String
   
   Dim RowCount As Long
   Dim blnEOF As Boolean
   Dim i As Long
   Dim lngTemp() As Long
   
   Dim strprint As String
   
   
   Preview_Report = False
   
   in_ORG_ID = mParam("ORG_ID")
   
   in_FROM_ORG_ID = mParam("FROM_ORG_ID")
   in_TO_ORG_ID = mParam("TO_ORG_ID")
   in_FROM_EQ_TYPE_CODE = mParam("FROM_EQ_TYPE_CODE")
   in_TO_EQ_TYPE_CODE = mParam("TO_EQ_TYPE_CODE")
   
   in_BUDGET_EQUIP_TYPE = mParam("BUDGET_EQUIP_TYPE")
   in_DOH_NO = mParam("DOH_NO")
   in_DOC_NO = mParam("DOC_NO")
   in_start_doc_date = mParam("START_DOC_DATE")
   in_end_doc_date = mParam("END_DOC_DATE")
   in_FLAG_FOR_JOB = mParam("FLAG_FOR_JOB")
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
  
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_ID", in_FROM_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TO_ORG_ID", in_TO_ORG_ID) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(in_FROM_EQ_TYPE_CODE)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_EQ_TYPE_CODE", in_FROM_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_TO_EQ_TYPE_CODE)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "TO_EQ_TYPE_CODE", in_TO_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(in_DOH_NO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", Format_Machine(in_DOH_NO, False)) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_DOC_NO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_start_doc_date)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "START_DOC_DATE", DateDMY2YMD(in_start_doc_date)) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_end_doc_date)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "END_DOC_DATE", DateDMY2YMD(in_end_doc_date)) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_FLAG_FOR_JOB)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "FFJ", in_FLAG_FOR_JOB) Then GoTo BEFORE_EXIT
   End If
   
   
   If Not CallService(gSASc, "E3_RepEMSR302", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   RowCount = val(gSASc.SASDGetValue(rcode, "ROW_COUNT"))

   out_doh_no = gSASc.SASDGetValue(rcode, "DOH_NO")
   out_DOC_NO = gSASc.SASDGetValue(rcode, "DOC_NO")
   out_doc_date = gSASc.SASDGetValue(rcode, "DOC_DATE")
   out_exp_part = gSASc.SASDGetValue(rcode, "EXP_PART")
   out_doc_ref = gSASc.SASDGetValue(rcode, "DOC_REF")
'
   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = G_FONTSIZEDETAIL
   mVSP.FontBold = G_FONTBOLDDETAIL
   
   
   ReDim lngTemp(C_COL_COUNT) As Long
   For i = LBound(lngTemp()) To UBound(lngTemp())
      lngTemp(i) = 1
   Next i
'
   For row = 1 To RowCount
      Call ClearTempdata(pData)

      pData.DOH_NO = GetParam(out_doh_no, lngTemp(0), blnEOF)
      pData.DOC_NO = GetParam(out_DOC_NO, lngTemp(1), blnEOF)
      pData.DOC_DATE = GetParam(out_doc_date, lngTemp(2), blnEOF)
      pData.EXP_PART = GetParam(out_exp_part, lngTemp(3), blnEOF)
      pData.DOC_REF = GetParam(out_doc_ref, lngTemp(4), blnEOF)

      dblTotal = dblTotal + val(Format(pData.EXP_PART, "###0.00"))


      Call GetData(pData)
      Call PrintDetail(row)

   Next row

   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontBold = G_FONTBOLDDETAIL
   mVSP.FontSize = 12 'G_FONTSIZEDETAIL

   strprint = "|||รวม|" & Format(dblTotal, "#,##0.00") & "|" & VSP_NEW_LINE
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, strprint, mVSP.PageHeight - (mVSP.MarginBottom + 300))
   
   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, 5, 5)
   Call mVSP.AddTable(CONST_FORMAT_TABLE_DETAIL, "", strprint, mCol, , , , , , True)
   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, 5, 5)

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

Private Sub ClearTempdata(pData As OutputType)
On Error GoTo ErrHandle

   pData.DOC_DATE = ""
   pData.DOC_NO = ""
   pData.DOC_REF = ""
   pData.DOH_NO = ""
   pData.EXP_PART = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTempdata")
   err.Raise gErrhandler.LastErrNo, "ClearTempdata", gErrhandler.LastErrMsg
End Sub


Private Sub PrintDetail(No As Long)
On Error GoTo ErrHandle

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sDetail As String
   sDetail = No & "|" & mReport.DOH_NO & "|" & mReport.DOC_NO & "|" & mReport.DOC_DATE & "|" & mReport.EXP_PART & "|" & mReport.DOC_REF
   
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************

   .FontName = G_FONTNAMEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   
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


Private Function GetData(pData As OutputType) As Boolean
On Error GoTo ErrHandle
   GetData = False
   
   
   If Len(pData.DOH_NO) > 0 Then
      pData.DOH_NO = Format_Machine(pData.DOH_NO)
   End If
   pData.DOC_DATE = UserDateToThai(pData.DOC_DATE)
   pData.EXP_PART = Format_Number(pData.EXP_PART)
   
   
   mReport.DOH_NO = pData.DOH_NO
   mReport.DOC_NO = pData.DOC_NO
   mReport.DOC_DATE = pData.DOC_DATE
   mReport.EXP_PART = pData.EXP_PART
   mReport.DOC_REF = pData.DOC_REF
   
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
   .FontSize = 12 'G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   .FontBold = G_FONTBOLDHEADER
   
   sCaption1 = "ศูนย์เครื่องจักรกล จาก |" & mParam("ORG_CODE_SCODE") & space$(1) & ":" & space$(1) & mParam("ORG_NAME") & " ถึง " & mParam("ORG_CODE_SCODE_TO") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_TO") & VSP_NEW_LINE
   sCaption2 = "|" & "หมายเลขเครื่องจักรกล" & space$(2) & mParam("DOH_NO") & "|" & VSP_NEW_LINE
   sCaption3 = "|" & "เลขที่ใบเบิก พ.1-04" & space$(2) & mParam("DOC_NO") & "|" & VSP_NEW_LINE
   sCaption4 = "|" & "ประเภทการใช้งาน" & space$(2) & GetFlagForJobDesc(mParam("FLAG_FOR_JOB")) & "|" & VSP_NEW_LINE
   
   Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
   
   
   If Len(mParam("DOH_NO")) > 0 Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & sCaption2, mCol, , , , , , True)
   End If
   If Len(mParam("DOC_NO")) > 0 Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & sCaption3, mCol, , , , , , True)
   End If
   If Len(mParam("FLAG_FOR_JOB")) > 0 Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & sCaption4, mCol, , , , , , True)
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

Private Function PrintHeaderTable()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption As String
Dim lngLineSpacing As Long

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   lngLineSpacing = .LineSpacing
   
   .FontName = G_FONTNAMEHEADER
   .FontSize = 12 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
       
   .TableBorder = tbAll
   
   sCaption = "ลำดับที่|หมายเลขเครื่องจักรกล|เลขที่ใบเบิกอะไหล่|วันที่เบิกอะไหล่|ค่าอะไหล่และวัสดุ|อ้างถึง" & VSP_NEW_LINE
   Call .AddTable(CONST_FORMAT_TABLE, "", sCaption, mCol, , , , , False, True)
   
   .LineSpacing = lngLineSpacing
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder
   
End With

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Function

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


Private Sub PrintHeaderReport()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String


   'sCaption1 = "|" & REPORT_NAME & "|หน้าที่" & space$(2) & mVSP.CurrentPage & ";"
   sCaption1 = "|" & REPORT_NAME & "|" & VSP_NEW_LINE
   If Len(mParam("START_DOC_DATE")) > 0 And Len(mParam("END_DOC_DATE")) > 0 Then
      sCaption2 = mBudgetEquipTypeDesc & "|วันที่" & space$(2) & mParam("START_DOC_DATE") & space$(2) & "ถึง" & space$(2) & mParam("END_DOC_DATE") & "|วันที่พิมพ์ :" & space$(2) & Left$(mParam("DATETIME"), 16) & VSP_NEW_LINE
   Else
      sCaption2 = mBudgetEquipTypeDesc & "||วันที่พิมพ์ :" & space$(2) & Left$(mParam("DATETIME"), 16) & VSP_NEW_LINE
   End If
   
'   sCaption2 = "|วันที่" & space$(2) & mParam("START_DOC_DATE") & space$(2) & "ถึง" & space$(2) & mParam("END_DOC_DATE") & "|วันที่พิมพ์ :" & space$(2) & Left$(  mParam("DATETIME"),16) & ";"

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
