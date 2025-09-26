VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR823"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR823"
Private Const SCREEN_ID As String = "EMSR823"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private sAPPROVE_DATE As String
Private mOverleyY As Double
Private Const CONST_FORMAT_HEADER_REPORT = "<60|^20|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADERCON_REPORT = "<80|^10|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE = "^3|^5|^6|^7|^7|^6|^11|^7|^6|^5" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = "^3|^5|<6|^7|<7|^6|<11|<7|<6|>5" & VSP_NEW_LINE

Private Type TypeMachine
'-----------
   No As String 'ลำดับ
   RESULT_DOC_NO As String
   RESULT_DOC_DATE As String
   BIDDER_NAME As String
   BIDDER_CARD_ID As String
   BIDDER_ADDRESS As String
   BIDDER_COMPANY As String
   BIDDER_COMP_NO As String
   TOTAL_PRICE As String
   ORG_CODE_SCODE As String
End Type

Private mReport() As TypeMachine

Private Const CONST_COL_COUNT = 10
Private Const CONST_NO = 0
Private Const CONST_RESULT_DOC_NO = 1
Private Const CONST_RESULT_DOC_DATE = 2
Private Const CONST_BIDDER_NAME = 3
Private Const CONST_BIDDER_CARD_ID = 4
Private Const CONST_BIDDER_ADDRESS = 5
Private Const CONST_BIDDER_COMPANY = 6
Private Const CONST_BIDDER_COMP_NO = 7
Private Const CONST_TOTAL_PRICE = 8
Private Const CONST_ORG_CODE_SCODE = 9

Private Type TypeTotalSale
   TOTAL_PRICE As Double
End Type

Private mReportTotal(0) As TypeTotalSale

'----------
Private lngTextHeight As Long
Private mDefineAge As String
Private Const CONST_MAX_ROW = 27
Private Const gMajorStatus = "Y"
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

   .PaperSize = pprA4
   .Orientation = orLandscape
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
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
Dim lngRowCount As Long, iNoCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long

Dim in_DISPOSAL_DATE_FROM As String
Dim in_DISPOSAL_DATE_TO As String
Dim in_BUDGET_YEAR As String
 
Dim in_EQ_TYPE_CODE_FROM As String, in_EQ_TYPE_CODE_TO As String
Dim in_ORG_CODE_SCODE_FROM As String, in_ORG_CODE_SCODE_TO As String

Dim out_RESULT_DOC_NO As String
Dim out_RESULT_DOC_DATE As String
Dim out_BIDDER_NAME As String
Dim out_BIDDER_CARD_ID As String
Dim out_BIDDER_ADDRESS As String
Dim out_BIDDER_COMPANY As String
Dim out_BIDDER_COMP_NO As String
Dim out_TOTAL_PRICE As String
Dim out_ORG_CODE_SCODE As String

Dim lngRESULT_DOC_NO As Long
Dim lngRESULT_DOC_DATE As Long
Dim lngBIDDER_NAME As Long
Dim lngBIDDER_CARD_ID As Long
Dim lngBIDDER_ADDRESS As Long
Dim lngBIDDER_COMPANY As Long
Dim lngBIDDER_COMP_NO As Long
Dim lngTOTAL_PRICE As Long
Dim lngORG_CODE_SCODE As Long

Dim iNo As Long, iNn As Long
Dim New_ORG_CODE_SCODE As String

Dim mServiceName As String
Dim blnEOF As Boolean

preview_report = False
in_DISPOSAL_DATE_FROM = DateDMY2YMD(Trim$(mPara("DISPOSAL_DATE_FROM")))
in_DISPOSAL_DATE_TO = DateDMY2YMD(Trim$(mPara("DISPOSAL_DATE_TO")))
in_BUDGET_YEAR = mPara("BUDGET_YEAR")

in_ORG_CODE_SCODE_FROM = Trim$(mPara("ORG_CODE_SCODE_FROM"))
in_ORG_CODE_SCODE_TO = Trim$(mPara("ORG_CODE_SCODE_TO"))
If Len(in_ORG_CODE_SCODE_FROM) > 0 Then
   in_ORG_CODE_SCODE_FROM = Format_OrgAddress(in_ORG_CODE_SCODE_FROM, False)
End If
If Len(in_ORG_CODE_SCODE_TO) > 0 Then
   in_ORG_CODE_SCODE_TO = Format_OrgAddress(in_ORG_CODE_SCODE_TO, False)
End If

in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_DATE_FROM", in_DISPOSAL_DATE_FROM) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_DATE_TO", in_DISPOSAL_DATE_TO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_FROM", in_ORG_CODE_SCODE_FROM) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_TO", in_ORG_CODE_SCODE_TO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
mServiceName = "E8_RepEMSR821"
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

out_RESULT_DOC_NO = SASDGetValue(gSaSc, rcode, "RESULT_DOC_NO")
out_RESULT_DOC_DATE = SASDGetValue(gSaSc, rcode, "RESULT_DOC_DATE")
out_BIDDER_NAME = SASDGetValue(gSaSc, rcode, "BIDDER_NAME")
out_BIDDER_CARD_ID = SASDGetValue(gSaSc, rcode, "BIDDER_CARD_ID")
out_BIDDER_ADDRESS = SASDGetValue(gSaSc, rcode, "BIDDER_ADDRESS")
out_BIDDER_COMPANY = SASDGetValue(gSaSc, rcode, "BIDDER_COMPANY")
out_BIDDER_COMP_NO = SASDGetValue(gSaSc, rcode, "BIDDER_COMP_NO")
out_TOTAL_PRICE = SASDGetValue(gSaSc, rcode, "TOTAL_PRICE")
out_ORG_CODE_SCODE = SASDGetValue(gSaSc, rcode, "ORG_FULLCODE")


lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
ReDim pData(CONST_COL_COUNT - 1) As String
ReDim mReport(1) As TypeMachine

lngRESULT_DOC_NO = 1: lngRESULT_DOC_DATE = 1
lngBIDDER_NAME = 1: lngBIDDER_CARD_ID = 1
lngBIDDER_ADDRESS = 1: lngBIDDER_COMPANY = 1
lngBIDDER_COMP_NO = 1: lngTOTAL_PRICE = 1
lngORG_CODE_SCODE = 1
 
iNo = 1

Call SET_FormatPage
mVSP.newlineSymbol = VSP_NEW_LINE
mVSP.TableSep = VSP_TABLE_SEP
mVSP.StartDoc
mVSP.FontName = G_FONTNAMEDETAIL
mVSP.FontSize = 12 'G_FONTSIZEDETAIL
mVSP.FontBold = G_FONTBOLDDETAIL

For i = 1 To lngRowCount


   pData(CONST_NO) = iNo
   pData(CONST_RESULT_DOC_NO) = Trim$(GetParam(out_RESULT_DOC_NO, lngRESULT_DOC_NO, blnEOF))
   pData(CONST_RESULT_DOC_DATE) = GetParam(out_RESULT_DOC_DATE, lngRESULT_DOC_DATE, blnEOF)
   pData(CONST_BIDDER_NAME) = Trim$(GetParam(out_BIDDER_NAME, lngBIDDER_NAME, blnEOF))
   pData(CONST_BIDDER_CARD_ID) = Trim$(GetParam(out_BIDDER_CARD_ID, lngBIDDER_CARD_ID, blnEOF))
   pData(CONST_BIDDER_ADDRESS) = Trim$(GetParam(out_BIDDER_ADDRESS, lngBIDDER_ADDRESS, blnEOF))
   pData(CONST_BIDDER_COMPANY) = Trim$(GetParam(out_BIDDER_COMPANY, lngBIDDER_COMPANY, blnEOF))
   pData(CONST_BIDDER_COMP_NO) = Trim$(GetParam(out_BIDDER_COMP_NO, lngBIDDER_COMP_NO, blnEOF))
   pData(CONST_TOTAL_PRICE) = Format_Number(GetParam(out_TOTAL_PRICE, lngTOTAL_PRICE, blnEOF), 2, True)
   pData(CONST_ORG_CODE_SCODE) = Trim$(GetParam(out_ORG_CODE_SCODE, lngORG_CODE_SCODE, blnEOF))
   pData(CONST_ORG_CODE_SCODE) = IIf(pData(CONST_ORG_CODE_SCODE) <> "", Format_OrgAddress(pData(CONST_ORG_CODE_SCODE), True), pData(CONST_ORG_CODE_SCODE))
 
 '---------

   New_ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   If Trim$(pData(CONST_ORG_CODE_SCODE)) = Trim$(mReport(1).ORG_CODE_SCODE) Then
      iNn = iNo
      pData(CONST_NO) = ""
      iNo = iNn

      pData(CONST_ORG_CODE_SCODE) = ""

      
   ElseIf Trim$(pData(CONST_ORG_CODE_SCODE)) <> Trim$(mReport(1).ORG_CODE_SCODE) Then
      If i <> 1 Then
         Call PrintTotalByOrgCode
      End If
      iNo = iNo + 1
   End If

   Call GetData(pData)
   Call PrintDetail(i)
  mReport(1).ORG_CODE_SCODE = New_ORG_CODE_SCODE

   
Next

   If lngRowCount > 0 Then
      Call PrintTotalByOrgCode
   End If
mblLastPage = True
mVSP.EndDoc
Call PrintOverlayPageNo(mVSP, , mOverleyY)

preview_report = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   Err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Sub PrintTotalByOrgCode()
On Error GoTo ErrHandle
Dim sDetail As String, sHeader As String

sDetail = "||"
sDetail = sDetail & "||"
sDetail = sDetail & "||"
sDetail = sDetail & "||"
sDetail = sDetail & "|" & Format_Number(CStr(mReportTotal(0).TOTAL_PRICE), 2, True) & VSP_NEW_LINE


If lngTextHeight + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
   If mVSP.SaveFile Then
     If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
   mVSP.NewPage
End If

mVSP.FontBold = True
mVSP.FontUnderline = True
Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, sHeader, sDetail, mCol)
mVSP.FontBold = False
mVSP.FontUnderline = False
mReportTotal(0).TOTAL_PRICE = 0
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotalByOrgCode")
   Err.Raise gErrhandler.LastErrNo, "PrintTotalByOrgCode", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail(ByVal Index As Long)
On Error GoTo ErrHandle
Dim sCaption As String
Dim sDetail As String
Dim sHeader As String
Dim StartY As Long
Dim lngMaxRow As Long
Dim tblBorder As TableBorderSettings

lngMaxRow = val(mVSP.CurrentPage) * val(CONST_MAX_ROW)

If Index > lngMaxRow Then   'check ว่า จำนวน record มากกว่าในแต่ละหน้าหรือยัง
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.NewPage
End If

tblBorder = mVSP.TableBorder
'mVSP.TableBorder = tbColumns
If Index = 1 Then  '  แถวแรก
   StartY = mVSP.currentY
   lngTextHeight = 100
End If
StartY = mVSP.currentY

sDetail = mReport(1).No & "|"
sDetail = sDetail & mReport(1).ORG_CODE_SCODE & "|" & mReport(1).RESULT_DOC_NO & "|"
sDetail = sDetail & ThaiDate(mReport(1).RESULT_DOC_DATE) & "|" & mReport(1).BIDDER_NAME & "|"
sDetail = sDetail & mReport(1).BIDDER_CARD_ID & "|"
sDetail = sDetail & mReport(1).BIDDER_ADDRESS & "|"
sDetail = sDetail & mReport(1).BIDDER_COMPANY & "|"
sDetail = sDetail & mReport(1).BIDDER_COMP_NO & "|"
sDetail = sDetail & Format_Number(mReport(1).TOTAL_PRICE, 2, True) & VSP_NEW_LINE

If lngTextHeight + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
   If mVSP.SaveFile Then
     If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If

   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
   mVSP.NewPage
End If

Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, sHeader, sDetail, mCol)

'########### Add Total #############
 mReportTotal(0).TOTAL_PRICE = mReportTotal(0).TOTAL_PRICE + val(Format_Number(mReport(1).TOTAL_PRICE, 2, False))
'########### End Add Total #############


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub GetData(pData() As String)
On Error GoTo ErrHandle

   mReport(0).No = mReport(1).No
   mReport(0).RESULT_DOC_NO = mReport(1).RESULT_DOC_NO
   mReport(0).RESULT_DOC_DATE = mReport(1).RESULT_DOC_DATE
   mReport(0).BIDDER_NAME = mReport(1).BIDDER_NAME
   mReport(0).BIDDER_CARD_ID = mReport(1).BIDDER_CARD_ID
   mReport(0).BIDDER_ADDRESS = mReport(1).BIDDER_ADDRESS
   mReport(0).BIDDER_COMPANY = mReport(1).BIDDER_COMPANY
   mReport(0).BIDDER_COMP_NO = mReport(1).BIDDER_COMP_NO
   mReport(0).TOTAL_PRICE = mReport(1).TOTAL_PRICE
   mReport(0).ORG_CODE_SCODE = mReport(1).ORG_CODE_SCODE
      
   mReport(1).No = pData(CONST_NO)
   mReport(1).RESULT_DOC_NO = pData(CONST_RESULT_DOC_NO)
   mReport(1).RESULT_DOC_DATE = pData(CONST_RESULT_DOC_DATE)
   mReport(1).BIDDER_NAME = pData(CONST_BIDDER_NAME)
   mReport(1).BIDDER_CARD_ID = pData(CONST_BIDDER_CARD_ID)
   mReport(1).BIDDER_ADDRESS = pData(CONST_BIDDER_ADDRESS)
   mReport(1).BIDDER_COMPANY = pData(CONST_BIDDER_COMPANY)
   mReport(1).BIDDER_COMP_NO = pData(CONST_BIDDER_COMP_NO)
   mReport(1).TOTAL_PRICE = pData(CONST_TOTAL_PRICE)
   mReport(1).ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   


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

If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
   sCaption3 = "งานเงินทุนหมุนเวียนเครื่องจักรกลของกรมทางหลวง"
Else
   sCaption3 = "นอกเงินทุนหมุนเวียน"
End If
sCaption1 = "รายงานผลการดำเนินการขายทอดตลาดเครื่องจักรกลประจำปี " & mPara("BUDGET_YEAR")
sCaption2 = "หน้าที่ " & mVSP.CurrentPage
'sCaption3 = "เครื่องจักรกลที่ได้รับอนุมัติให้จำหน่ายจากคณะกรรมการบริหารฯ " & mDefineAge & " เท่า "
sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
'sCaption5 = "ครั้งที่ " & mPara("TIMES_NO") & "/" & mPara("BUDGET_YEAR") & " วันที่อนุมัติ " & ThaiShortDate(sAPPROVE_DATE)
With mVSP

     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder
      mOverleyY = .currentY
      Call PrintHeaderGlobal(mVSP, sCaption1, sCaption3, GetServerUserDate(True), , , , "<28|^44|>28" & VSP_NEW_LINE)
      

'     .FontName = G_FONTNAMETOP
'     .FontSize = G_FONTSIZETOP  ' 16
'     .TableBorder = tbNone
'
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption3 & vbCrLf
'
'     '=================  New Line ==================
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption1
'     .FontSize = G_FONTSIZEHEADER  '14
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption2 & vbCrLf
'     '=================  New Line ==================
'     .FontSize = G_FONTSIZEHEADER  '14
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption4 & vbCrLf
'      '=================  New Line ==================
''     .FontSize = G_FONTSIZETOP  ' 16
''     .FontBold = True
''     .TextAlign = taCenterTop
''     .Text = sCaption5 & vbCrLf
'
'      'Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "||;", mCol)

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
Dim sFlag As Boolean

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder

   .TableBorder = tbNone
   .FontSize = G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   
   sCaption1 = "เงื่อนไข : วันที่จำหน่าย จาก : " & Trim$(mPara("DISPOSAL_DATE_FROM"))
   If Trim$(mPara("DISPOSAL_DATE_TO")) <> "" Then
      sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("DISPOSAL_DATE_TO"))
   End If
   
   If Trim$(mPara("ORG_CODE_SCODE_FROM")) <> "" Then
      sCaption1 = sCaption1 & " ศูนย์เครื่องจักรกล จาก " & Trim$(mPara("ORG_CODE_SCODE_FROM")) & ":" & Trim$(mPara("ORG_NAME_FROM"))
      If Trim$(mPara("ORG_CODE_SCODE_TO")) <> "" Then
         sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("ORG_CODE_SCODE_TO")) & ":" & Trim$(mPara("ORG_NAME_TO"))
      End If
   End If
   
   If Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "" Then
      sCaption1 = sCaption1 & vbCrLf & " รหัสประเภทเครื่องจักรกล จาก " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & ":" & Trim$(mPara("EQ_NAME_FROM"))
      If Trim$(mPara("EQ_TYPE_CODE_TO")) <> "" Then
         sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("EQ_TYPE_CODE_TO")) & ":" & Trim$(mPara("EQ_NAME_TO"))
      End If
   End If
   
   Call .AddTable(CONST_FORMAT_HEADERCON_REPORT, sHeader, sCaption1 & "||" & VSP_NEW_LINE, mCol)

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

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   lngstartY = .currentY
   lngLineSpacing = .LineSpacing

   .FontName = G_FONTNAMEHEADER
   .FontSize = 13 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER

   .TableBorder = tbColumns
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   '########################  Line 1 ##################################

   sCaption = "ลำดับ|ศูนย์เครื่อง|เลขที่ พ.1-26|วันที่ พ.1-26|ชื่อผู้ประมูลได้|เลขที่บัตร|ที่อยู่|บริษัท|ทะเบียนการค้า|ยอดขาย" & VSP_NEW_LINE
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)

   '########################  Line 2 ##################################
   sCaption = "ที่|จักรกล||||ประชาชน||||" & VSP_NEW_LINE

   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)

   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.MarginLeft, mVSP.currentY
   .DrawLine mVSP.PageWidth - mVSP.MarginRight, lngstartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY

   .LineSpacing = lngLineSpacing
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
'   Call PrintFooter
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

