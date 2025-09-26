VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR802"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR802"
Private Const SCREEN_ID As String = "EMSR802"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean

Private Const CONST_FORMAT_HEADER_REPORT = "<80|^10|>10" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT_2 = "<10|^70|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE
'Private Const CONST_FORMAT_HEADER_TABLE = "     ^!3|^!6|^!5| ^5| ^5|^!3|^5| ^5|^!3| ^5| ^5|^!3| ^5| ^5|^!3| ^5| ^5|^3;"
'Private Const CONST_FORMAT_HEADER_TABLE_2 = "^!3|^!6|^!5|^!5|^!5|^!3|^!5|^!5|^!3|^!5|^!5|^!3|^!5|^!5|^!3|^!5|^!5|^3;"
'Private Const CONST_FORMAT_DETAIL_TABLE = "         ^3| ^6| ^5| >5| >5| >3| >5| >5| >3 |>5| >5| >3| >5| >5| >3| >5| >5|>3;"


Private Const CONST_FORMAT_HEADER_TABLE_ORG = "^!3|^!6|^5|^5|^!3 |^5|^5 |^!3|^5|^5|^!3|^5|^5|^!3|^5 |^5 |^3" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE_ORG_2 = "^!3|^!6|^!5|^!5|^!3|^!5|^!5|^!3|^!5|^!5|^!3|^!5|^!5|^!3|^!5|^!5|^3" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE_ORG = "^3|^6|>5 |>5 |>3 |>5|>5|>3 |>5 |>5 |>3 |>5 |>5 |>3 |>5 |>5 |>3" & VSP_NEW_LINE

Private Const CONST_FORMAT_HEADER_TABLE_EQ_TYPE = "     ^!3|^!6|^!5| ^5| ^5|^!3|^5| ^5|^!3| ^5| ^5|^!3| ^5| ^5|^!3| ^5| ^5|^3" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE_EQ_TYPE_2 = "^!3|^!6|^!5|^!5|^!5|^!3|^!5|^!5|^!3|^!5|^!5|^!3|^!5|^!5|^!3|^!5|^!5|^3" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE_EQ_TYPE = "         ^3| ^6| ^5| >5| >5| >3| >5| >5| >3 |>5| >5| >3| >5| >5| >3| >5| >5|>3" & VSP_NEW_LINE


Private Type TypeBugetYear
   BUGET_YEAR As String
   RENT_AMOUNT As String   ' ค่าเช่าต่อปี
   EXPENSE_AMOUNT As String   ' ค่าซ่อมต่อปี
   UTILIZATION As String   ' UTILIZATION(%)
End Type

Private mBugetYear() As TypeBugetYear

Private Type TypeReport

   No As String
   DOH_NO As String   ' หมายเลขเครื่องจักรกล
   EQ_NAME As String   'ประเภทเครื่องจักรกล/สมรรถนะ
   ORG_CODE_SCODE As String   '  รหัสหน่วยงานEx. 51000   -> VB. 510-00
   Org_Name As String
   RENT_AMOUNT As String   ' ค่าเช่าต่อปี
   EXPENSE_AMOUNT As String   ' ค่าซ่อมต่อปี
   UTILIZATION As String   ' UTILIZATION(%)
   
   BUDGET_YEAR As String   ' ปีงบประมาณ
   EQ_TYPE_CODE As String
   EQ_TYPE_NAME As String   'ประเภทเครื่องจักรกล
   EQ_CAP_NAME As String   ' สมรรถนะ

End Type

Private mReport() As TypeReport



Private Const CONST_COL_COUNT = 12
Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1 ' หมายเลขเครื่องจักรกล
Private Const CONST_EQ_NAME = 2 'ประเภทเครื่องจักรกล/สมรรถนะ
Private Const CONST_ORG_CODE_SCODE = 3 '  รหัสหน่วยงานEx. 51000   -> VB. 510-00
Private Const CONST_ORG_NAME = 4 'ประเภทเครื่องจักรกล/สมรรถนะ
Private Const CONST_RENT_AMOUNT = 5  ' ค่าเช่าต่อปี
Private Const CONST_EXPENSE_AMOUNT = 6 ' ค่าซ่อมต่อปี
Private Const CONST_UTILIZATION = 7  ' UTILIZATION(%)
Private Const CONST_BUDGET_YEAR = 8 ' ปีงบประมาณ
Private Const CONST_EQ_TYPE_CODE = 9
Private Const CONST_EQ_TYPE_NAME = 10 'ประเภทเครื่องจักรกล
Private Const CONST_EQ_CAP_NAME = 11 ' สมรรถนะ

Private Const RENT_AMOUNT_NAME = "ค่าเช่า ปี "
Private Const EXPENSE_AMOUNT_RENT_NAME = "ค่าซ่อม ปี "
Private Const UTILIZATION_NAME = "UTL ปี "

Private Const KEY_RENT_AMOUNT = "RENT_AMOUNT_"
Private Const KEY_EXPENSE_AMOUNT = "EXPENSE_AMOUNT_"
Private Const KEY_UTILIZATION = "UTILIZATION_AMOUNT_"

Private lngTextHeight As Long
Private iNoCount As Long

Private mblLastPage As Boolean

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set mPara = New Collection
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

If Not mPara Is Nothing Then Set mPara = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
   Call mPara.Add(Item, Key)
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)

End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle

Dim i As Long
For i = 1 To mPara.count
    mPara.Remove i
Next
Set mPara = Nothing
Set mPara = New Collection

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean

End Function

Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

If mVSP Is Nothing Then GoTo BEFORE_EXIT
clsReport_Previews = preview_report(ErrCode)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(ErrCode As Long) As Boolean

End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
   Set mVSP = RHS
End Property

Private Sub SET_FormatPage()
On Error GoTo ErrHandle

With mVSP

'   '.PaperSize = pprFanfoldUS
'   .PaperSize = pprUser
'   .PaperWidth = G_PAPER_WIDTH          '20160   '14
'   .PaperHeight = G_PAPER_HEIGHT      '15840  '11
'   .Orientation = orPortrait
'   .MarginTop = G_MARGINTOP
'   .MarginBottom = G_MARGINBOTTOM
'   .MarginLeft = G_LETTER_MARGINLEFT
'   .MarginRight = G_LETTER_MARGINRIGHT
'   .TableBorder = tbNone

   .PaperSize = pprA4
   .Orientation = orLandscape
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .MarginLeft = 350
   .MarginRight = 350
   .TableBorder = tbNone

End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_FormatPage")
   Err.Raise gErrhandler.LastErrNo, "SET_FormatPage", gErrhandler.LastErrMsg
End Sub

Private Function preview_report(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim in_SERVICE_OPTION As String, in_DOC_NO As String
Dim in_BUDGET_YEAR As String, in_ORG_CODE_SCODE_FROM As String
Dim in_ORG_CODE_SCODE_TO As String, in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String, in_FLAG_EXCEED As String
Dim in_BUDGET_YEAR_FROM As String, in_BUDGET_YEAR_TO As String
Dim out_ORG_CODE_SCODE As String, out_DOH_NO As String
Dim out_EQ_TYPE_NAME As String, out_EQ_CAP_NAME As String
Dim out_BUDGET_YEAR As String, out_RENT_AMOUNT As String
Dim out_EXPENSE_AMOUNT As String, out_UTILIZATION As String
Dim out_ORG_NAME As String
Dim lng_ORG_CODE_SCODE As Long, lng_DOH_NO As Long
Dim lng_EQ_TYPE_NAME As Long, lng_EQ_CAP_NAME As Long
Dim lng_BUDGET_YEAR As Long, lng_RENT_AMOUNT As Long
Dim lng_EXPENSE_AMOUNT As Long, lng_UTILIZATION As Long
Dim lng_ORG_NAME As Long
Dim s_RENT_AMOUNT As String, s_EXPENSE_AMOUNT As String
Dim s_UTILIZATION As String, in_TIMES_NO As String
Dim mServiceName As String
Dim blnEOF As Boolean

preview_report = False
in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
in_BUDGET_YEAR_FROM = val(in_BUDGET_YEAR) - 5
in_BUDGET_YEAR_TO = val(in_BUDGET_YEAR) - 1
If Trim$(mPara("SERVICE_OPTION")) = "1" Then  ' หน่วยงาน
   in_SERVICE_OPTION = "1"
ElseIf Trim$(mPara("SERVICE_OPTION")) = "2" Then 'ประเภท
   in_SERVICE_OPTION = "2"
ElseIf Trim$(mPara("SERVICE_OPTION")) = "3" Then 'หลังพิจารณาเสนอ
   in_SERVICE_OPTION = "3"
   in_TIMES_NO = Trim$(mPara("TIMES_NO"))
ElseIf Trim$(mPara("SERVICE_OPTION")) = "4" Then 'หลังพิจารณาเสนอ
   in_SERVICE_OPTION = "4"
   in_TIMES_NO = Trim$(mPara("TIMES_NO"))
End If

If Trim$(mPara("ORG_CODE_FROM")) <> "" And Trim$(mPara("ORG_CODE_TO")) <> "" Then
   in_ORG_CODE_SCODE_FROM = Format_OrgAddress(Trim$(mPara("ORG_CODE_FROM")), False)
   in_ORG_CODE_SCODE_TO = Format_OrgAddress(Trim$(mPara("ORG_CODE_TO")), False)
End If
in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR_FROM", in_BUDGET_YEAR_FROM) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR_TO", in_BUDGET_YEAR_TO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "LIKE_DOC_NO", "N") Then GoTo BEFORE_EXIT

If in_ORG_CODE_SCODE_FROM <> "" And in_ORG_CODE_SCODE_TO <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_FROM", in_ORG_CODE_SCODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_TO", in_ORG_CODE_SCODE_TO) Then GoTo BEFORE_EXIT
End If

If in_EQ_TYPE_CODE_FROM <> "" And in_EQ_TYPE_CODE_TO <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
End If

If in_TIMES_NO <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "TIMES_NO", in_TIMES_NO) Then GoTo BEFORE_EXIT
End If

mServiceName = "E8_RepEMSR802"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   'GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

out_ORG_CODE_SCODE = SASDGetValue(gSaSc, rcode, "ORG_CODE_SCODE")
out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
out_EQ_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
out_BUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
out_RENT_AMOUNT = SASDGetValue(gSaSc, rcode, "RENT_AMOUNT")
out_EXPENSE_AMOUNT = SASDGetValue(gSaSc, rcode, "EXPENSE_AMOUNT")
out_UTILIZATION = SASDGetValue(gSaSc, rcode, "UTILIZATION")

lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
ReDim pData(CONST_COL_COUNT - 1) As String
ReDim mReport(1) As TypeReport

lng_ORG_CODE_SCODE = 1: lng_DOH_NO = 1
lng_EQ_TYPE_NAME = 1: lng_EQ_CAP_NAME = 1
lng_BUDGET_YEAR = 1: lng_RENT_AMOUNT = 1
lng_EXPENSE_AMOUNT = 1: lng_UTILIZATION = 1
lng_ORG_NAME = 1


Call CalBugetYear
Call SET_FormatPage
mVSP.newlineSymbol = VSP_NEW_LINE
mVSP.TableSep = VSP_TABLE_SEP
mVSP.StartDoc
mVSP.FontName = G_FONTNAMEDETAIL
mVSP.FontSize = 12 'G_FONTSIZEDETAIL
mVSP.FontBold = G_FONTBOLDDETAIL
iNoCount = 0
For i = 1 To lngRowCount

   pData(CONST_DOH_NO) = Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
   pData(CONST_DOH_NO) = IIf(pData(CONST_DOH_NO) <> "", Format_Machine(pData(CONST_DOH_NO), True), pData(CONST_DOH_NO))
   pData(CONST_BUDGET_YEAR) = Trim$(GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF))
   pData(CONST_EQ_TYPE_NAME) = GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF)
   pData(CONST_EQ_CAP_NAME) = GetParam(out_EQ_CAP_NAME, lng_EQ_CAP_NAME, blnEOF)
   pData(CONST_EQ_NAME) = pData(CONST_EQ_TYPE_NAME) & " " & pData(CONST_EQ_CAP_NAME)
   pData(CONST_ORG_CODE_SCODE) = Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF))
   pData(CONST_ORG_CODE_SCODE) = IIf(pData(CONST_ORG_CODE_SCODE) <> "", Format_OrgAddress(pData(CONST_ORG_CODE_SCODE), True), pData(CONST_ORG_CODE_SCODE))
   pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
   pData(CONST_RENT_AMOUNT) = Format_Number(GetParam(out_RENT_AMOUNT, lng_RENT_AMOUNT, blnEOF), 2, False)
   pData(CONST_EXPENSE_AMOUNT) = Format_Number(GetParam(out_EXPENSE_AMOUNT, lng_EXPENSE_AMOUNT, blnEOF), 2, False)
   pData(CONST_UTILIZATION) = Format_Number(GetParam(out_UTILIZATION, lng_UTILIZATION, blnEOF), 2, False)
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
      If Trim$(pData(CONST_ORG_CODE_SCODE)) <> Trim$(mReport(1).ORG_CODE_SCODE) Then
         iNoCount = 0
         iNoCount = iNoCount + 1
         pData(CONST_NO) = iNoCount
         GoTo STEP_2
      End If
   Else  ' ประเภท
      If Trim$(Mid$(pData(CONST_DOH_NO), 1, 2)) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
         iNoCount = 0
         iNoCount = iNoCount + 1
         pData(CONST_NO) = iNoCount
         GoTo STEP_2
      End If
   End If
   If Trim$(pData(CONST_DOH_NO)) <> Trim$(mReport(1).DOH_NO) Then
      iNoCount = iNoCount + 1
      pData(CONST_NO) = iNoCount
   End If
   
STEP_2:
   Call GetData(pData)
   Call PrintDetail(i, lngRowCount)
      
Next
mblLastPage = True
'Call PrintFooter
mVSP.EndDoc

preview_report = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   Err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Sub ClearValues()
On Error GoTo ErrHandle
Dim i As Long

For i = 0 To UBound(mBugetYear)
   mBugetYear(i).EXPENSE_AMOUNT = ""
   mBugetYear(i).RENT_AMOUNT = ""
   mBugetYear(i).UTILIZATION = ""
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddValues")
   Err.Raise gErrhandler.LastErrNo, "AddValues", gErrhandler.LastErrMsg
End Sub

Private Sub AddValues()
On Error GoTo ErrHandle
Dim i As Long

For i = 0 To UBound(mBugetYear)
   If Trim$(mBugetYear(i).BUGET_YEAR) = Trim$(mReport(1).BUDGET_YEAR) Then
      mBugetYear(i).EXPENSE_AMOUNT = mReport(1).EXPENSE_AMOUNT
      mBugetYear(i).RENT_AMOUNT = mReport(1).RENT_AMOUNT
      mBugetYear(i).UTILIZATION = mReport(1).UTILIZATION
      Exit For
   End If
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddValues")
   Err.Raise gErrhandler.LastErrNo, "AddValues", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail(ByVal Index As Long, ByVal lngRowCount As Long)
On Error GoTo ErrHandle
Dim sCaption As String, sHeaderCaption As String
Dim sDetail As String
Dim sHeader As String
Dim StartY As Long
Dim i As Long
Dim blnFlagPrint As Boolean

If Trim$(mPara("TYPE")) = "TYPE_ORG" Then  ' หน่วยงาน
   sHeaderCaption = mReport(1).ORG_CODE_SCODE & " : " & mReport(1).Org_Name
Else
   sHeaderCaption = mReport(1).EQ_TYPE_CODE & " : " & mReport(1).EQ_TYPE_NAME
End If

If Index = 1 Then  '  แถวแรก
   mVSP.FontBold = True
   StartY = mVSP.currentY
   Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sHeaderCaption & "||" & VSP_NEW_LINE, mCol)
   lngTextHeight = mVSP.currentY - StartY   ' เก็บความสูงของ text
   mVSP.FontBold = False
   Call AddValues
Else
   If Trim$(mReport(0).DOH_NO) <> Trim$(mReport(1).DOH_NO) Then
      blnFlagPrint = True
   Else
      Call AddValues
      If Index = lngRowCount Then
         blnFlagPrint = True
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
'   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
'      If Trim$(mReport(0).ORG_CODE_SCODE) <> Trim$(mReport(1).ORG_CODE_SCODE) Then
'         mVSP.FontBold = True
'         Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sHeaderCaption & "||;", mCol)
'         mVSP.FontBold = False
'      End If
'   Else  ' ประเภท
'      If Trim$(mReport(0).EQ_TYPE_CODE) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
'         mVSP.FontBold = True
'         Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sHeaderCaption & "||;", mCol)
'         mVSP.FontBold = False
'      End If
'   End If
   
End If

If blnFlagPrint Then
   sDetail = mReport(0).No & "|" & mReport(0).DOH_NO
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
      'sCaption = mReport(0).EQ_TYPE_CODE
      sCaption = ""
   Else
      sCaption = mReport(0).ORG_CODE_SCODE & "|"
   End If
   sDetail = sDetail & "|" & sCaption
   For i = 0 To UBound(mBugetYear)
      If i <> UBound(mBugetYear) Then
         sDetail = sDetail & Format_Number(mBugetYear(i).RENT_AMOUNT, 2, True) & "|" & Format_Number(mBugetYear(i).EXPENSE_AMOUNT, 2, True) & "|"
         sDetail = sDetail & Format_Number(mBugetYear(i).UTILIZATION, 2, True) & "|"
      Else
         sDetail = sDetail & Format_Number(mBugetYear(i).RENT_AMOUNT, 2, True) & "|" & Format_Number(mBugetYear(i).EXPENSE_AMOUNT, 2, True) & "|"
         sDetail = sDetail & Format_Number(mBugetYear(i).UTILIZATION, 2, True) & VSP_NEW_LINE
      End If
   Next
   
   If (lngTextHeight * 3) + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
      If mVSP.SaveFile Then
        If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
      Call PrintFooter
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If
      mVSP.NewPage
   End If
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
      Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE_ORG, sHeader, sDetail, mCol)
   Else
      Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, sHeader, sDetail, mCol)
   End If
   Call ClearValues '  clear data ใน่แต่ละปี
   Call AddValues
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
      If Trim$(mReport(0).ORG_CODE_SCODE) <> Trim$(mReport(1).ORG_CODE_SCODE) Then
         mVSP.FontBold = True
         Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sHeaderCaption & "||" & VSP_NEW_LINE, mCol)
         mVSP.FontBold = False
      End If
   Else  ' ประเภท
      If Trim$(mReport(0).EQ_TYPE_CODE) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
         mVSP.FontBold = True
         Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sHeaderCaption & "||" & VSP_NEW_LINE, mCol)
         mVSP.FontBold = False
      End If
   End If
   
End If



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub GetData(pData() As String)
On Error GoTo ErrHandle

   mReport(0).No = mReport(1).No
   mReport(0).DOH_NO = mReport(1).DOH_NO
   mReport(0).EQ_NAME = mReport(1).EQ_NAME
   mReport(0).ORG_CODE_SCODE = mReport(1).ORG_CODE_SCODE
   mReport(0).Org_Name = mReport(1).Org_Name
   mReport(0).RENT_AMOUNT = mReport(1).RENT_AMOUNT
   mReport(0).EXPENSE_AMOUNT = mReport(1).EXPENSE_AMOUNT
   mReport(0).UTILIZATION = mReport(1).UTILIZATION
   mReport(0).BUDGET_YEAR = mReport(1).BUDGET_YEAR
   mReport(0).EQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
   mReport(0).EQ_TYPE_NAME = mReport(1).EQ_TYPE_NAME
   mReport(0).EQ_CAP_NAME = mReport(1).EQ_CAP_NAME

   mReport(1).No = pData(CONST_NO)
   mReport(1).DOH_NO = pData(CONST_DOH_NO)
   mReport(1).EQ_NAME = pData(CONST_EQ_NAME)
   mReport(1).ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   mReport(1).Org_Name = pData(CONST_ORG_NAME)
   mReport(1).RENT_AMOUNT = pData(CONST_RENT_AMOUNT)
   mReport(1).EXPENSE_AMOUNT = pData(CONST_EXPENSE_AMOUNT)
   mReport(1).UTILIZATION = pData(CONST_UTILIZATION)
   mReport(1).BUDGET_YEAR = pData(CONST_BUDGET_YEAR)
   mReport(1).EQ_TYPE_CODE = Trim$(Mid$(pData(CONST_DOH_NO), 1, 2))
   mReport(1).EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
   mReport(1).EQ_CAP_NAME = pData(CONST_EQ_CAP_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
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
Dim lngCurrentY As Long, lngCurrentX As Long

If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ในเงินทุน
   sCaption1 = gBudgetEquipType.NonGov_Desc & "ค่าเครื่องจักรกลของกรมทางหลวง"
Else
   sCaption1 = gBudgetEquipType.Gov_Desc & "ค่าเครื่องจักรกลของกรมทางหลวง"
End If
sCaption2 = "หน้าที่ " & mVSP.CurrentPage

sCaption3 = "รายงานเปรียบเทียบ ค่าเช่า,ค่าใช้จ่ายและเปอร์เซ็นต์การใช้งาน 5 ปี ย้อนหลัง ของเครื่องจักรกลที่ขอจำหน่าย "
sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
sCaption5 = "ประจำปีงบประมาณ " & mPara("BUDGET_YEAR")

With mVSP
      
     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder
     
     .FontName = G_FONTNAMETOP
     .FontSize = G_FONTSIZETOP  ' 16
     .TableBorder = tbNone
     '=================  New Line ==================
     .FontBold = True
     .TextAlign = taCenterTop
     .Text = sCaption1
     .FontSize = G_FONTSIZEHEADER  '14
     .FontBold = False
     .TextAlign = taRightTop
     .Text = sCaption2 & vbCrLf
     
     '=================  New Line ==================
     .FontSize = G_FONTSIZETOP  ' 16
     .FontBold = True
     lngCurrentX = mVSP.currentX
     lngCurrentY = mVSP.currentY
     Call .AddTable(CONST_FORMAT_HEADER_REPORT_2, sHeader, "|" & sCaption3 & "|" & VSP_NEW_LINE, mCol)
     mVSP.currentX = lngCurrentX
     mVSP.currentY = lngCurrentY
     .FontSize = G_FONTSIZEHEADER  '14
     .FontBold = False
     Call .AddTable(CONST_FORMAT_HEADER_REPORT_2, sHeader, "||" & sCaption4 & VSP_NEW_LINE, mCol)
     
     '=================  New Line ==================
     .FontSize = G_FONTSIZETOP  ' 16
     .FontBold = True
     .TextAlign = taCenterTop
     .Text = sCaption5 & vbCrLf
      
      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "||" & VSP_NEW_LINE, mCol)
      
     .FontSize = lngFSize
     .FontBold = blnFBold
     .TableBorder = tblBorder

End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderCondition()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String, sCaption3 As String
Dim sHeader As String

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   
   .TableBorder = tbNone
   .FontSize = G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   .TableBorder = tbNone
   If Trim$(mPara("ORG_CODE_FROM")) <> "" And Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "" Then
   
      sCaption1 = "เงื่อนไข : หน่วยงาน จาก : " & Trim$(mPara("ORG_CODE_FROM")) & " : " & Trim$(mPara("ORG_NAME_FROM"))
      sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("ORG_CODE_TO")) & " : " & Trim$(mPara("ORG_NAME_TO"))

      sCaption2 = "             รหัสประเภทเครื่องจักรกล จาก : " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & " : " & Trim$(mPara("EQ_TYPE_NAME_FROM"))
      sCaption2 = sCaption2 & " ถึง " & Trim$(mPara("EQ_TYPE_CODE_TO")) & " : " & Trim$(mPara("EQ_TYPE_NAME_TO"))
   
   ElseIf Trim$(mPara("ORG_CODE_FROM")) <> "" Then
      sCaption1 = "เงื่อนไข : หน่วยงาน จาก : " & Trim$(mPara("ORG_CODE_FROM")) & " : " & Trim$(mPara("ORG_NAME_FROM"))
      sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("ORG_CODE_TO")) & " : " & Trim$(mPara("ORG_NAME_TO"))
   Else
      sCaption1 = "เงื่อนไข : รหัสประเภทเครื่องจักรกล จาก : " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & " : " & Trim$(mPara("EQ_TYPE_NAME_FROM"))
      sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("EQ_TYPE_CODE_TO")) & " : " & Trim$(mPara("EQ_TYPE_NAME_TO"))
   End If
   
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      sCaption3 = "แบ่งตาม : หน่วยงาน"
   Else
      sCaption3 = "แบ่งตาม : รหัสประเภทเครื่องจักรกล"
   End If
   
   Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption1 & "||" & VSP_NEW_LINE, mCol)
   If Trim$(sCaption2) <> "" Then
      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption2 & "||" & VSP_NEW_LINE, mCol)
   End If
   Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption3 & "||" & VSP_NEW_LINE, mCol)
   
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder

End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderCondition")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderCondition", gErrhandler.LastErrMsg
End Sub

Private Sub CalBugetYear()
On Error GoTo ErrHandle
Dim sYear1 As String, sYear2 As String
Dim sYear3 As String, sYear4 As String
Dim sYear5 As String, sYearCur As String
ReDim mBugetYear(4) As TypeBugetYear
Dim i As Long

sYearCur = val(mPara("BUDGET_YEAR"))
sYear5 = val(mPara("BUDGET_YEAR")) - 1
sYear4 = val(mPara("BUDGET_YEAR")) - 2
sYear3 = val(mPara("BUDGET_YEAR")) - 3
sYear2 = val(mPara("BUDGET_YEAR")) - 4
sYear1 = val(mPara("BUDGET_YEAR")) - 5

For i = 0 To 4

   If i = 0 Then
      mBugetYear(i).BUGET_YEAR = sYear1
   ElseIf i = 1 Then
      mBugetYear(i).BUGET_YEAR = sYear2
   ElseIf i = 2 Then
      mBugetYear(i).BUGET_YEAR = sYear3
   ElseIf i = 3 Then
      mBugetYear(i).BUGET_YEAR = sYear4
   ElseIf i = 4 Then
      mBugetYear(i).BUGET_YEAR = sYear5
   End If
   mBugetYear(i).EXPENSE_AMOUNT = ""
   mBugetYear(i).RENT_AMOUNT = ""
   mBugetYear(i).UTILIZATION = ""
   
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalBugetYear")
   Err.Raise gErrhandler.LastErrNo, "CalBugetYear", gErrhandler.LastErrMsg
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
Dim i As Long

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   lngstartY = .currentY
   
   .FontName = G_FONTNAMEHEADER
   .FontSize = G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
       
   .TableBorder = tbNone
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   '########################  Line 1 ##################################
   sCaption = "ลำ ดับ|หมายเลขเครื่องจักร|"
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      'sCaption = sCaption & "รหัสประเภท|"
   Else
      
      sCaption = sCaption & "หน่วยงาน|"
   End If
   
   For i = 0 To UBound(mBugetYear)
      If i = UBound(mBugetYear) Then
         sCaption = sCaption & "|ปี " & mBugetYear(i).BUGET_YEAR & "|" & VSP_NEW_LINE
      Else
         sCaption = sCaption & "|ปี " & mBugetYear(i).BUGET_YEAR & "||"
      End If
   Next
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then  ' เรียงตามหน่วยงาน
      Call .AddTable(CONST_FORMAT_HEADER_TABLE_ORG, sHeader, sCaption, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE_ORG, 3, 17)
   Else
      Call .AddTable(CONST_FORMAT_HEADER_TABLE_EQ_TYPE, sHeader, sCaption, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, 4, 18)
   End If
   
   '########################  Line 2 ##################################
   sCaption = "ที่|กล|"
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      'sCaption = sCaption & "เครื่องจักรกล|"
   Else
      
      sCaption = sCaption & "|"
   End If
   sCaption = sCaption & "ค่าเช่า|ค่าช่อม|Util (%)|"
   sCaption = sCaption & "ค่าเช่า|ค่าช่อม|Util (%)|"
   sCaption = sCaption & "ค่าเช่า|ค่าช่อม|Util (%)|"
   sCaption = sCaption & "ค่าเช่า|ค่าช่อม|Util (%)|"
   sCaption = sCaption & "ค่าเช่า|ค่าช่อม|Util (%)" & VSP_NEW_LINE
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then  ' เรียงตามหน่วยงาน
      Call .AddTable(CONST_FORMAT_HEADER_TABLE_ORG_2, sHeader, sCaption, mCol)
   Else
      Call .AddTable(CONST_FORMAT_HEADER_TABLE_EQ_TYPE_2, sHeader, sCaption, mCol)
   End If

   
   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.MarginLeft, mVSP.currentY
   .DrawLine mVSP.PageWidth - mVSP.MarginRight, lngstartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder
   
End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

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
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooter()
Dim yy As String
Dim XX As String
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

   With mVSP
   
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMEBOTTOM
      .FontSize = G_FONTSIZEBOTTOM
      .FontBold = G_FONTBOLDBOTTOM
      
      yy = mVSP.currentY
      XX = mVSP.currentX
      .currentX = mVSP.MarginLeft
      .currentY = mVSP.PageHeight - (mVSP.MarginBottom + lngTextHeight)
      .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      .TextAlign = taLeftMiddle
      .Text = "รหัสรายงาน : " & SCREEN_ID
      .TextAlign = taCenterMiddle
      .Text = "กรมทางหลวง"
      .TextAlign = taRightMiddle
      .Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
      .currentX = XX
      .currentY = yy
      
      .FontSize = lngFSize
      .FontBold = blnFBold
      .TableBorder = tblBorder
      
   End With
   
   
End Sub

