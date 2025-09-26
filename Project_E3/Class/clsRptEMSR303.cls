VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR303"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSR303"
Private Const REPORT_NAME As String = "รายงานสรุปใบสั่งการบริการหล่อลื่น"
Private Const SCREEN_ID = "EMSR303"
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
'Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean

Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean

Private mBudgetEquipTypeDesc As String

Private Const C_COL_COUNT = 12
Private Type OutputType
   DOC_NO As String
   DOC_DATE As String
   SERVICE_TYPE As String
   ORG_CODE_OPERATE As String
   SERVICE_CAR As String
   
   ORG_CODE_RENT As String
   DOH_NO As String
   SERVICE_CODE As String
   SUM_PETROL As String
   SUM_PART As String
   
   SUM_LABOUR As String
   SUM_PRIVATE As String
   SUM_TOTAL As String
End Type

Private mReport As OutputType
Private mCol() As Long

Private Const CONST_FORMAT_TABLE = "       ^4|^7|^8|^11|^7|^7|^7|^7|^4|^6|^6|^6|^6|^7" & VSP_NEW_LINE '14 cols
Private Const CONST_FORMAT_TABLE_DETAIL = "^4|^7|<8|<11|^7|<7|^7|<7|^4|>6|>6|>6|>6|>7" & VSP_NEW_LINE '14 cols
Private Const CONST_FORMAT_HEADER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT = "<95|<5" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT2 = "<5|<95" & VSP_NEW_LINE

Private mPreviousDocNo As String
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
   Dim dblTotalPetrol As Double
   Dim dblTotalPart As Double
   Dim dblTotalLabour As Double
   Dim dblTotalPrivate As Double
   Dim dblTotal As Double
   
   Dim in_BUDGET_EQUIP_TYPE As String
   Dim in_DOH_NO As String
   Dim in_SERVICE_TYPE As String

   Dim in_FROM_ORG_ID As String
   Dim in_TO_ORG_ID As String
   Dim in_FROM_EQ_TYPE_CODE As String
   Dim in_TO_EQ_TYPE_CODE As String
   
   Dim in_start_doc_date As String
   Dim in_end_doc_date As String
   
   
   Dim out_DOC_NO As String
   Dim out_doc_date As String
   Dim out_SERVICE_TYPE As String
   Dim out_ORG_CODE_OPERATE As String
   Dim out_SERVICE_CAR As String
   Dim out_org_code_rent As String
   Dim out_doh_no As String
   Dim out_SERVICE_CODE As String
   Dim out_SUM_PETROL As String
   Dim out_SUM_PART As String
   Dim out_SUM_LABOUR As String
   Dim out_SUM_PRIVATE As String
   
   Dim i As Long
   Dim lngTemp() As Long
   Dim RowCount As Long
   Dim blnEOF As Boolean
   
   Dim strprint As String
   
   Preview_Report = False
   
   in_FROM_ORG_ID = mParam("FROM_ORG_ID")
   in_TO_ORG_ID = mParam("TO_ORG_ID")
   in_FROM_EQ_TYPE_CODE = mParam("FROM_EQ_TYPE_CODE")
   in_TO_EQ_TYPE_CODE = mParam("TO_EQ_TYPE_CODE")
   in_DOH_NO = mParam("DOH_NO")
   in_SERVICE_TYPE = mParam("SERVICE_TYPE")
   in_BUDGET_EQUIP_TYPE = mParam("BUDGET_EQUIP_TYPE")
   in_start_doc_date = mParam("START_DOC_DATE")
   in_end_doc_date = mParam("END_DOC_DATE")
   
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_TYPE", in_SERVICE_TYPE) Then GoTo BEFORE_EXIT
  
   If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_ID", in_FROM_ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "TO_ORG_ID", in_TO_ORG_ID) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(in_DOH_NO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", Format_Machine(in_DOH_NO, False)) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(in_FROM_EQ_TYPE_CODE)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_EQ_TYPE_CODE", in_FROM_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_TO_EQ_TYPE_CODE)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "TO_EQ_TYPE_CODE", in_TO_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Len(Trim$(in_start_doc_date)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "START_DOC_DATE", DateDMY2YMD(in_start_doc_date)) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_end_doc_date)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "END_DOC_DATE", DateDMY2YMD(in_end_doc_date)) Then GoTo BEFORE_EXIT
   End If
   
   
   If Not CallService(gSASc, "E3_RepEMSR303", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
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

   out_DOC_NO = gSASc.SASDGetValue(rcode, "DOC_NO")
   out_doc_date = gSASc.SASDGetValue(rcode, "DOC_DATE")
   out_SERVICE_TYPE = gSASc.SASDGetValue(rcode, "SERVICE_TYPE")
   out_ORG_CODE_OPERATE = gSASc.SASDGetValue(rcode, "ORG_CODE_OPERATE")
   out_SERVICE_CAR = gSASc.SASDGetValue(rcode, "SERVICE_CAR")
   
   out_org_code_rent = gSASc.SASDGetValue(rcode, "ORG_CODE_RENT")
   out_doh_no = gSASc.SASDGetValue(rcode, "DOH_NO")
   out_SERVICE_CODE = gSASc.SASDGetValue(rcode, "SERVICE_CODE")
   out_SUM_PETROL = gSASc.SASDGetValue(rcode, "SUM_PETROL")
   out_SUM_PART = gSASc.SASDGetValue(rcode, "SUM_PART")
   
   out_SUM_LABOUR = gSASc.SASDGetValue(rcode, "SUM_LABOUR")
   out_SUM_PRIVATE = gSASc.SASDGetValue(rcode, "SUM_PRIVATE")

   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
  
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 12 'G_FONTSIZEDETAIL
   mVSP.FontBold = G_FONTBOLDDETAIL
   
   ReDim lngTemp(C_COL_COUNT) As Long
   For i = LBound(lngTemp()) To UBound(lngTemp())
      lngTemp(i) = 1
   Next i
   
   For row = 1 To RowCount
      Call ClearTempdata(pData)
      
      pData.DOC_DATE = GetParam(out_doc_date, lngTemp(0), blnEOF)
      pData.DOC_NO = GetParam(out_DOC_NO, lngTemp(1), blnEOF)
      pData.DOH_NO = GetParam(out_doh_no, lngTemp(2), blnEOF)
      pData.ORG_CODE_OPERATE = GetParam(out_ORG_CODE_OPERATE, lngTemp(3), blnEOF)
      pData.ORG_CODE_RENT = GetParam(out_org_code_rent, lngTemp(4), blnEOF)
      pData.SERVICE_CAR = GetParam(out_SERVICE_CAR, lngTemp(5), blnEOF)
      pData.SERVICE_CODE = GetParam(out_SERVICE_CODE, lngTemp(6), blnEOF)
      pData.SERVICE_TYPE = GetParam(out_SERVICE_TYPE, lngTemp(7), blnEOF)
      pData.SUM_LABOUR = GetParam(out_SUM_LABOUR, lngTemp(8), blnEOF)
      pData.SUM_PART = GetParam(out_SUM_PART, lngTemp(9), blnEOF)
      pData.SUM_PETROL = GetParam(out_SUM_PETROL, lngTemp(10), blnEOF)
      pData.SUM_PRIVATE = GetParam(out_SUM_PRIVATE, lngTemp(11), blnEOF)
      pData.SUM_TOTAL = val(Format(pData.SUM_LABOUR, "###0.00")) + val(Format(pData.SUM_PART, "###0.00")) + val(Format(pData.SUM_PETROL, "###0.00")) + val(Format(pData.SUM_PRIVATE, "###0.00"))
      
      dblTotalLabour = dblTotalLabour + val(Format(pData.SUM_LABOUR, "###0.00"))
      dblTotalPart = dblTotalPart + val(Format(pData.SUM_PART, "###0.00"))
      dblTotalPetrol = dblTotalPetrol + val(Format(pData.SUM_PETROL, "###0.00"))
      dblTotalPrivate = dblTotalPrivate + val(Format(pData.SUM_PRIVATE, "###0.00"))
      dblTotal = dblTotal + val(Format(pData.SUM_TOTAL, "###0.00"))
      
      
      Call GetData(pData)
      Call PrintDetail(row)
   
   Next row
   
   
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontBold = G_FONTBOLDDETAIL
   mVSP.FontSize = 12 'G_FONTSIZEDETAIL
   
   strprint = "||||||||รวม|" & Format(dblTotalLabour, "#,##0.00") & "|" & Format(dblTotalPetrol, "#,##0.00") & "|" & Format(dblTotalPart, "#,##0.00") & "|" & Format(dblTotalPrivate, "#,##0.00") & "|" & Format(dblTotal, "#,##0.00") & VSP_NEW_LINE
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, strprint, mVSP.PageHeight - (mVSP.MarginBottom + 300))
   
   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, 10, 14)
   Call mVSP.AddTable(CONST_FORMAT_TABLE_DETAIL, "", strprint, mCol, , , , , , True)
   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, 10, 14)
   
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
   pData.DOH_NO = ""
   pData.ORG_CODE_OPERATE = ""
   pData.ORG_CODE_RENT = ""
   pData.SERVICE_CAR = ""
   pData.SERVICE_CODE = ""
   pData.SERVICE_TYPE = ""
   pData.SUM_LABOUR = ""
   pData.SUM_PART = ""
   pData.SUM_PETROL = ""
   pData.SUM_PRIVATE = ""
   pData.SUM_TOTAL = ""
   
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
     
   If mPreviousDocNo = mReport.DOC_NO Then
      sDetail = "|" & _
                "|" & _
                "|" & _
                "|" & _
                "|" & _
                "|" & _
              mReport.ORG_CODE_RENT & "|" & _
              mReport.DOH_NO & "|" & _
              mReport.SERVICE_CODE & "|" & _
              mReport.SUM_LABOUR & "|" & _
              mReport.SUM_PETROL & "|" & _
              mReport.SUM_PART & "|" & _
              mReport.SUM_PRIVATE & "|" & _
              mReport.SUM_TOTAL & VSP_NEW_LINE
   Else
      sDetail = No & "|" & _
              mReport.DOC_DATE & "|" & _
              mReport.DOC_NO & "|" & _
              mReport.SERVICE_TYPE & "|" & _
              mReport.ORG_CODE_OPERATE & "|" & _
              mReport.SERVICE_CAR & "|" & _
              mReport.ORG_CODE_RENT & "|" & _
              mReport.DOH_NO & "|" & _
              mReport.SERVICE_CODE & "|" & _
              mReport.SUM_LABOUR & "|" & _
              mReport.SUM_PETROL & "|" & _
              mReport.SUM_PART & "|" & _
              mReport.SUM_PRIVATE & "|" & _
              mReport.SUM_TOTAL & VSP_NEW_LINE
   End If
      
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
  
   mPreviousDocNo = mReport.DOC_NO
  
  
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
   

  pData.DOC_DATE = UserDateToThai(pData.DOC_DATE)

   
   
   If Len(pData.DOH_NO) > 0 Then
      pData.DOH_NO = Format_Machine(pData.DOH_NO, True)
   End If
   If Len(pData.SERVICE_CAR) > 0 Then
      pData.SERVICE_CAR = Format_Machine(pData.SERVICE_CAR, True)
   End If
   If Len(pData.SERVICE_TYPE) > 0 Then
      pData.SERVICE_TYPE = GetServiceTypeDesc2(pData.SERVICE_TYPE)
   End If
   pData.SUM_LABOUR = Format_Number(pData.SUM_LABOUR)
   pData.SUM_PART = Format_Number(pData.SUM_PART)
   pData.SUM_PETROL = Format_Number(pData.SUM_PETROL)
   pData.SUM_PRIVATE = Format_Number(pData.SUM_PRIVATE)
   pData.SUM_TOTAL = Format_Number(pData.SUM_TOTAL)
   
   
   mReport.DOC_NO = pData.DOC_NO
   mReport.DOC_DATE = pData.DOC_DATE
   mReport.SERVICE_TYPE = pData.SERVICE_TYPE
   mReport.ORG_CODE_OPERATE = pData.ORG_CODE_OPERATE
   mReport.SERVICE_CAR = pData.SERVICE_CAR
   
   
   mReport.ORG_CODE_RENT = pData.ORG_CODE_RENT
   mReport.DOH_NO = pData.DOH_NO
   mReport.SERVICE_CODE = pData.SERVICE_CODE
   mReport.SUM_PETROL = pData.SUM_PETROL
   mReport.SUM_PART = pData.SUM_PART
   
   mReport.SUM_LABOUR = pData.SUM_LABOUR
   mReport.SUM_PRIVATE = pData.SUM_PRIVATE
   mReport.SUM_TOTAL = pData.SUM_TOTAL
   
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

Private Function PrintHeaderCondition()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String, sCaption3 As String, sCaption4  As String, sCaption5 As String
Dim strTemp As String
Dim LastY As Double

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   
   .TableBorder = tbNone
   .FontSize = G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   .FontBold = G_FONTBOLDHEADER
   
   sCaption1 = "ศูนย์เครื่องจักรกล จาก " & space$(2) & mParam("ORG_CODE_SCODE") & space$(1) & ":" & space$(1) & mParam("ORG_NAME") & " ถึง " & mParam("ORG_CODE_SCODE_TO") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_TO") & "||" & VSP_NEW_LINE
   
   Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
   
   
   
   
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
   
   sCaption = "ลำดับที่|วันที่ใบสั่ง" & vbCrLf & "บริการ|เลขที่ใบสั่งบริการ|ประเภทใบสั่งบริการ|รหัสศูนย์" & vbCrLf & "เครื่องจักรกล|หมายเลขรถ" & vbCrLf & "บริการ|ศูนย์" & vbCrLf & "เครื่องจักรกล" & vbCrLf & "ผู้เช่า|หมายเลข" & vbCrLf & "เครื่องจักรกล|รหัส" & vbCrLf & "บริการ|แรงงาน|ค่าน้ำมัน|ค่าอะไหล่|ค่าจ้าง|รวม" & VSP_NEW_LINE
   Call .AddTable(CONST_FORMAT_TABLE, "", sCaption, mCol, , , , , , True)
   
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
      .Orientation = orLandscape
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


'   sCaption1 = "|" & REPORT_NAME & "|หน้าที่" & space$(2) & mVSP.CurrentPage & ";"
   sCaption1 = "|" & REPORT_NAME & "|" & VSP_NEW_LINE
   
   If Len(mParam("START_DOC_DATE")) > 0 And Len(mParam("END_DOC_DATE")) > 0 Then
      sCaption2 = mBudgetEquipTypeDesc & "|วันที่" & space$(2) & mParam("START_DOC_DATE") & space$(2) & "ถึง" & space$(2) & mParam("END_DOC_DATE") & "|วันที่พิมพ์ :" & space$(2) & Left$(mParam("DATETIME"), 16) & VSP_NEW_LINE
   Else
      sCaption2 = mBudgetEquipTypeDesc & "||วันที่พิมพ์ :" & space$(2) & Left$(mParam("DATETIME"), 16) & VSP_NEW_LINE
   End If
   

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
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
   .EndTable
    
   .StartTable
      Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption2, mCol, , , , , , True)
      Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
      Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 1)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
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

