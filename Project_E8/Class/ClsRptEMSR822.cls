VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR822"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR822"
Private Const SCREEN_ID As String = "EMSR822"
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
'Private Const CONST_FORMAT_HEADER_TABLE = "^5|^6|^14|^7|^7|^8|^8|^10|^10|^10|^7|^8|;"
'Private Const CONST_FORMAT_DETAIL_TABLE = "^5|^6|^14|^7|^7|^8|^8|^10|^10|^10|^7|^8|;"
Private Const CONST_FORMAT_HEADER_TABLE = "^5|^7|^8|^6|^7|^8|^7|^7|^10|^10|^10|^8|^7|" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = "^5|^7|^8|^6|^7|<8|^7|^7|>10|>10|>10|<8|^7|" & VSP_NEW_LINE
Private Type TypeMachine

'-----------
   No As String 'ลำดับ
   ORG_CODE_SCODE As String    'รหัสหน่วยงานEx. 51000   -> VB. 510-00
   DOH_NO As String    'หมายเลขเครื่องจักรกล
   TIMES_NO As String
   BUDGET_YEAR As String
   APPROVE_DATE As String
   doc_no As String
   DOC_DATE As String
   ESTIMATE_VALUE As String
   PRICE_MIN As String
   PRICE_SALES As String
   P126_DOC_NO As String
   P126_DOC_DATE As String
   Org_Name As String
   EQ_NAME As String    'ชื่อประเภทเครื่องจักรกล /ชื่อสมรรถนะ
   EQ_TYPE_NAME As String    'ชื่อประเภทเครื่องจักรกล
   EQ_CAP_NAME As String    'ชื่อสมรรถนะ
   DISPOSAL_DATE As String
   
End Type

Private mReport() As TypeMachine

Private Type TypeTotalSale
   TOTAL_SALES As Double
End Type

Private mReportTotal(0) As TypeTotalSale
Private Const CONST_COL_COUNT = 18
Private Const CONST_NO = 0
Private Const CONST_ORG_CODE_SCODE = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_TIMES_NO = 3
Private Const CONST_BUDGET_YEAR = 4
Private Const CONST_APPROVE_DATE = 5
Private Const CONST_DOC_NO = 6
Private Const CONST_DOC_DATE = 7
Private Const CONST_ESTIMATE_VALUE = 8
Private Const CONST_PRICE_MIN = 9
Private Const CONST_PRICE_SALES = 10
Private Const CONST_P126_DOC_NO = 11
Private Const CONST_P126_DOC_DATE = 12
Private Const CONST_ORG_NAME = 13
Private Const CONST_EQ_NAME = 14
Private Const CONST_EQ_TYPE_NAME = 15
Private Const CONST_EQ_CAP_NAME = 16
Private Const CONST_DISPOSAL_DATE = 17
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
Dim in_DISPOSAL_DATE_TO As String, in_ORG_CODE_SCODE_FROM As String
Dim in_ORG_CODE_SCODE_TO As String, in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String

Dim out_ORG_CODE_SCODE As String, out_DOH_NO As String
Dim out_TIMES_NO As String, out_BUDGET_YEAR As String
Dim out_APPROVE_DATE As String, out_DOC_NO As String
Dim out_DOC_DATE As String, out_ESTIMATE_VALUE As String
Dim out_PRICE_MIN As String, out_PRICE_SALES As String
Dim out_P126_DOC_NO As String, out_P126_DOC_DATE As String
Dim out_ORG_NAME As String, out_DISPOSAL_DATE As String
Dim out_EQ_TYPE_NAME As String, out_EQ_CAP_NAME As String

Dim lng_ORG_CODE_SCODE As Long, lng_DOH_NO As Long
Dim lng_TIMES_NO As Long, lng_BUDGET_YEAR As Long
Dim lng_APPROVE_DATE As Long, lng_DOC_NO As Long
Dim lng_doc_date As Long, lng_ESTIMATE_VALUE As Long
Dim lng_PRICE_MIN As Long, lng_PRICE_SALES As Long
Dim lng_P126_DOC_NO As Long, lng_P126_DOC_DATE As Long
Dim lng_ORG_NAME As Long, lng_DISPOSAL_DATE As Long
Dim lng_EQ_TYPE_NAME As Long, lng_EQ_CAP_NAME As Long

Dim iNo As Long, iNn As Long
Dim New_ORG_CODE_SCODE As String

Dim mServiceName As String
Dim blnEOF As Boolean

preview_report = False
in_DISPOSAL_DATE_FROM = DateDMY2YMD(Trim$(mPara("DISPOSAL_DATE_FROM")))
in_DISPOSAL_DATE_TO = DateDMY2YMD(Trim$(mPara("DISPOSAL_DATE_TO")))

in_ORG_CODE_SCODE_FROM = Format_OrgAddress(Trim$(mPara("ORG_CODE_SCODE_FROM")), False)
in_ORG_CODE_SCODE_TO = Format_OrgAddress(Trim$(mPara("ORG_CODE_SCODE_TO")), False)
in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))

'If Not GetDefineAge Then GoTo BEFORE_EXIT

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_DATE_FROM", in_DISPOSAL_DATE_FROM) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_DATE_TO", in_DISPOSAL_DATE_TO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_FROM", in_ORG_CODE_SCODE_FROM) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_TO", in_ORG_CODE_SCODE_TO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT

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

out_ORG_CODE_SCODE = SASDGetValue(gSaSc, rcode, "ORG_CODE_SCODE")
out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
out_TIMES_NO = SASDGetValue(gSaSc, rcode, "TIMES_NO")
out_BUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
out_APPROVE_DATE = SASDGetValue(gSaSc, rcode, "APPROVE_DATE")
out_DOC_NO = SASDGetValue(gSaSc, rcode, "DOC_NO")
out_DOC_DATE = SASDGetValue(gSaSc, rcode, "DOC_DATE")
out_ESTIMATE_VALUE = SASDGetValue(gSaSc, rcode, "ESTIMATE_VALUE")
out_PRICE_MIN = SASDGetValue(gSaSc, rcode, "PRICE_MIN")
out_PRICE_SALES = SASDGetValue(gSaSc, rcode, "PRICE_SALES")
out_P126_DOC_NO = SASDGetValue(gSaSc, rcode, "P126_DOC_NO")
out_P126_DOC_DATE = SASDGetValue(gSaSc, rcode, "P126_DOC_DATE")
out_ORG_NAME = SASDGetValue(gSaSc, rcode, "Org_Name")
out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
out_EQ_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
out_DISPOSAL_DATE = SASDGetValue(gSaSc, rcode, "DISPOSAL_DATE")

'''out_ORG_CODE_SCODE = "52000|52000|53000|53000|53000|53000|53300|"
'''out_DOH_NO = "010204908|010204999|040054010|010204999|040054010|010204999|040054010|"
'''out_TIMES_NO = "1|1|1|2|2|2|1|"
'''out_BUDGET_YEAR = "2546|2546|2546|2546|2547|2547|2547|"
'''out_APPROVE_DATE = ""
'''out_DOC_NO = ""
'''out_DOC_DATE = ""
'''out_ESTIMATE_VALUE = "5000|2000|30000|5000|3000|2000|10000|"
'''out_PRICE_MIN = "2000|1000|10000|15000|1000|5000|2000|"
'''out_PRICE_SALES = "11000|5000|10000|15000|5000|10000|2000|"
'''out_P126_DOC_NO = ""
'''out_P126_DOC_DATE = ""
'''out_ORG_NAME = "น่าน|น่าน|เชียงใหม่|เชียงใหม่|เชียงใหม่|เชียงใหม่|เชียงราย|"
'''out_EQ_TYPE_NAME = "เครื่องตัดหญ้า|เครื่อง|เครื่องสูบน้ำ|ตัด|สูบ|กรอง|ตัด|"
'''out_EQ_CAP_NAME = "01|02|03|04|04|04|04|"

lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
ReDim pData(CONST_COL_COUNT - 1) As String
ReDim mReport(1) As TypeMachine

 lng_ORG_CODE_SCODE = 1: lng_DOH_NO = 1: lng_TIMES_NO = 1
 lng_BUDGET_YEAR = 1: lng_APPROVE_DATE = 1: lng_DOC_NO = 1
 lng_doc_date = 1: lng_ESTIMATE_VALUE = 1: lng_PRICE_MIN = 1
 lng_PRICE_SALES = 1: lng_P126_DOC_NO = 1
 lng_P126_DOC_DATE = 1: lng_ORG_NAME = 1
 lng_EQ_TYPE_NAME = 1: lng_DISPOSAL_DATE = 1
 lng_EQ_CAP_NAME = 1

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
   pData(CONST_ORG_CODE_SCODE) = Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF))
   pData(CONST_ORG_CODE_SCODE) = IIf(pData(CONST_ORG_CODE_SCODE) <> "", Format_OrgAddress(pData(CONST_ORG_CODE_SCODE), True), pData(CONST_ORG_CODE_SCODE))
   pData(CONST_DOH_NO) = Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
   pData(CONST_DOH_NO) = IIf(pData(CONST_DOH_NO) <> "", Format_Machine(pData(CONST_DOH_NO), True), pData(CONST_DOH_NO))
   pData(CONST_TIMES_NO) = Trim$(GetParam(out_TIMES_NO, lng_TIMES_NO, blnEOF))
   pData(CONST_BUDGET_YEAR) = GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF)
   pData(CONST_APPROVE_DATE) = GetParam(out_APPROVE_DATE, lng_APPROVE_DATE, blnEOF)
   pData(CONST_DOC_NO) = GetParam(out_DOC_NO, lng_DOC_NO, blnEOF)
   pData(CONST_DOC_DATE) = GetParam(out_DOC_DATE, lng_doc_date, blnEOF)
   pData(CONST_ESTIMATE_VALUE) = Format_Number(GetParam(out_ESTIMATE_VALUE, lng_ESTIMATE_VALUE, blnEOF))
   pData(CONST_PRICE_MIN) = Format_Number(GetParam(out_PRICE_MIN, lng_PRICE_MIN, blnEOF))
   pData(CONST_PRICE_SALES) = Format_Number(GetParam(out_PRICE_SALES, lng_PRICE_SALES, blnEOF), 2, True)
   pData(CONST_P126_DOC_NO) = GetParam(out_P126_DOC_NO, lng_P126_DOC_NO, blnEOF)
   pData(CONST_P126_DOC_DATE) = GetParam(out_P126_DOC_DATE, lng_P126_DOC_DATE, blnEOF)
   pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
   pData(CONST_EQ_NAME) = pData(CONST_EQ_TYPE_NAME) & " " & pData(CONST_EQ_CAP_NAME)
   pData(CONST_EQ_TYPE_NAME) = GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF)
   pData(CONST_EQ_CAP_NAME) = GetParam(out_EQ_CAP_NAME, lng_EQ_CAP_NAME, blnEOF)
   pData(CONST_DISPOSAL_DATE) = GetParam(out_DISPOSAL_DATE, lng_DISPOSAL_DATE, blnEOF)
 
  
 '---------
 '---------
   New_ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   If Trim$(pData(CONST_ORG_CODE_SCODE)) = Trim$(mReport(1).ORG_CODE_SCODE) Then
      iNn = iNo
      pData(CONST_NO) = ""
      iNo = iNn
      
      pData(CONST_ORG_CODE_SCODE) = ""
     
      'iNoCount = 0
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

'Call PrintFooter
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

sDetail = "|"
sDetail = sDetail & "||"
sDetail = sDetail & "||"
sDetail = sDetail & "|||"
sDetail = sDetail & "|"
sDetail = sDetail & "|"
sDetail = sDetail & Format_Number(CStr(mReportTotal(0).TOTAL_SALES), 2, True) & "|"
sDetail = sDetail & "|"
sDetail = sDetail & "|" & VSP_NEW_LINE


If lngTextHeight + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
   If mVSP.SaveFile Then
     If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If
'   Call PrintFooter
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
mReportTotal(0).TOTAL_SALES = 0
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

''If mReport(1).Org_Task = "C" Then
''   Call mVSP.NewPage
''End If

If Index > lngMaxRow Then   'check ว่า จำนวน record มากกว่าในแต่ละหน้าหรือยัง
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.NewPage
End If

tblBorder = mVSP.TableBorder
'mVSP.TableBorder = tbColumns
If Index = 1 Then  '  แถวแรก
   StartY = mVSP.currentY
   'Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||;", mCol)
   'lngTextHeight = mVSP.currentY - StartY   ' เก็บความสูงของ text
'Else
'
'   If Trim$(mReport(0).EQ_TYPE_CODE) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
'
'      Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption, mCol)
   
   
End If
StartY = mVSP.currentY

sDetail = mReport(1).No & "|"
sDetail = sDetail & mReport(1).ORG_CODE_SCODE & "|" & mReport(1).DOH_NO & "|"
sDetail = sDetail & mReport(1).TIMES_NO & "/" & mReport(1).BUDGET_YEAR & "|" & ThaiDate(mReport(1).APPROVE_DATE) & "|"
sDetail = sDetail & mReport(1).doc_no & "|" & ThaiDate(mReport(1).DOC_DATE) & "|" & ThaiDate(mReport(1).DISPOSAL_DATE) & "|"
sDetail = sDetail & Format_Number(mReport(1).ESTIMATE_VALUE, 2, True) & "|"
sDetail = sDetail & Format_Number(mReport(1).PRICE_MIN, 2, True) & "|"
sDetail = sDetail & Format_Number(mReport(1).PRICE_SALES, 2, True) & "|"
sDetail = sDetail & mReport(1).P126_DOC_NO & "|"
sDetail = sDetail & ThaiDate(mReport(1).P126_DOC_DATE) & "|" & VSP_NEW_LINE


If lngTextHeight + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
   If mVSP.SaveFile Then
     If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If
'   Call PrintFooter
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
   mVSP.NewPage
End If

Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, sHeader, sDetail, mCol)

'########### Add Total #############
 mReportTotal(0).TOTAL_SALES = mReportTotal(0).TOTAL_SALES + val(Format_Number(mReport(1).PRICE_SALES, 2, False))
'########### End Add Total #############

'mVSP.DrawLine mVSP.MarginLeft, StartY, mVSP.MarginLeft, mVSP.currentY
'mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, StartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY

'mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub
Private Function GetDefineAge() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sYear As String
Dim sMsgThai As String
Dim mServiceName As String
GetDefineAge = False


sYear = Trim$(mPara("BUDGET_YEAR"))

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "FLAG_APPROVE", gMajorStatus) Then GoTo BEFORE_EXIT

'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

mServiceName = "E8_GetDefineAge"
'rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT)
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   sMsgThai = "จำนวนเท่าของอายุการใช้งานมาตรฐาน" & vbNewLine & "กรุณากำหนดจำนวนเท่าของอายุการใช้งานมาตรฐานก่อน"
   Call GetResMsg(0, GetMsg(No_Data_Found, sMsgThai), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

mDefineAge = SASDGetValue(gSaSc, rcode, "DEFINE_AGE")

GetDefineAge = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDefineAge")
   Err.Raise gErrhandler.LastErrNo, "GetDefineAge", gErrhandler.LastErrMsg
End Function
Private Sub GetData(pData() As String)
On Error GoTo ErrHandle

   mReport(0).No = mReport(1).No
   mReport(0).ORG_CODE_SCODE = mReport(1).ORG_CODE_SCODE
   mReport(0).DOH_NO = mReport(1).DOH_NO
   mReport(0).TIMES_NO = mReport(1).TIMES_NO
   mReport(0).BUDGET_YEAR = mReport(1).BUDGET_YEAR
   mReport(0).APPROVE_DATE = mReport(1).APPROVE_DATE
   mReport(0).doc_no = mReport(1).doc_no
   mReport(0).DOC_DATE = mReport(1).DOC_DATE
   mReport(0).ESTIMATE_VALUE = mReport(1).ESTIMATE_VALUE
   mReport(0).PRICE_MIN = mReport(1).PRICE_MIN
   mReport(0).PRICE_SALES = mReport(1).PRICE_SALES
   mReport(0).P126_DOC_NO = mReport(1).P126_DOC_NO
   mReport(0).P126_DOC_DATE = mReport(1).P126_DOC_DATE
   mReport(0).Org_Name = mReport(1).Org_Name
   mReport(0).DISPOSAL_DATE = mReport(1).DISPOSAL_DATE
   'mReport(0).EQ_NAME = mReport(1).EQ_NAME
   'mReport(0).EQ_TYPE_NAME = mReport(1).EQ_TYPE_NAME
   'mReport(0).EQ_CAP_NAME = mReport(1).EQ_CAP_NAME

   mReport(1).No = pData(CONST_NO)
   mReport(1).ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   mReport(1).DOH_NO = pData(CONST_DOH_NO)
   mReport(1).TIMES_NO = pData(CONST_TIMES_NO)
   mReport(1).BUDGET_YEAR = pData(CONST_BUDGET_YEAR)
   mReport(1).APPROVE_DATE = pData(CONST_APPROVE_DATE)
   mReport(1).doc_no = pData(CONST_DOC_NO)
   mReport(1).DOC_DATE = pData(CONST_DOC_DATE)
   mReport(1).ESTIMATE_VALUE = pData(CONST_ESTIMATE_VALUE)
   mReport(1).PRICE_MIN = pData(CONST_PRICE_MIN)
   mReport(1).PRICE_SALES = pData(CONST_PRICE_SALES)
   mReport(1).P126_DOC_NO = pData(CONST_P126_DOC_NO)
   mReport(1).P126_DOC_DATE = pData(CONST_P126_DOC_DATE)
   mReport(1).Org_Name = pData(CONST_ORG_NAME)
   mReport(1).DISPOSAL_DATE = pData(CONST_DISPOSAL_DATE)
   'mReport(1).EQ_NAME = pData(CONST_EQ_NAME)
   'mReport(1).EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
   'mReport(1).EQ_CAP_NAME = pData(CONST_EQ_CAP_NAME)
   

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

sCaption1 = "รายงานผลการขายทอดตลาดเครื่องจักรกล นอกเงินทุนหมุนเวียน"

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

   'If Trim$(mPara("ORG_CODE_FROM")) <> "___-__" Then
      sCaption1 = "เงื่อนไข : ศูนย์เครื่องจักรกล จาก : " & Trim$(mPara("ORG_CODE_SCODE_FROM")) & " : " & Trim$(mPara("ORG_NAME_FROM"))
      sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("ORG_CODE_SCODE_TO")) & " : " & Trim$(mPara("ORG_NAME_TO"))
     ' sFlag = True
  ' End If
   'If sFlag = True Then
      sCaption2 = "            "
   'Else
   'sCaption2 = "เงื่อนไข"
   'End If

  ' If Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "" Then
      sCaption2 = sCaption2 & "   รหัสประเภทเครื่องจักรกล จาก : " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & " : " & Trim$(mPara("EQ_NAME_FROM"))
      sCaption2 = sCaption2 & " ถึง " & Trim$(mPara("EQ_TYPE_CODE_TO")) & " : " & Trim$(mPara("EQ_NAME_TO"))
  ' End If

   'If sFlag = True Then
      Call .AddTable(CONST_FORMAT_HEADERCON_REPORT, sHeader, sCaption1 & "||" & VSP_NEW_LINE, mCol)
  ' End If
   'If Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "" Then
   Call .AddTable(CONST_FORMAT_HEADERCON_REPORT, sHeader, sCaption2 & "||" & VSP_NEW_LINE, mCol)
   'Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption3 & "||;", mCol)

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
  
   sCaption = "ลำดับ|ศูนย์เครื่อง|หมายเลข|ครั้งที่/ปี|วันที่อนุมัติ|เลขที่ประกาศ|วันที่|วันที่|ราคาประเมินตาม|ราคาประเมิน|ราคาขาย|เลขที่ พ.1-26|วันที่ พ.1-26" & VSP_NEW_LINE
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)
   
   '########################  Line 2 ##################################
   sCaption = "ที่|จักรกล|เครื่องจักรกล|ที่อนุมัติ|||ประกาศ|จำหน่าย|สภาพจริง(จน2)|ขั้นต่ำ|||" & VSP_NEW_LINE
   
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


