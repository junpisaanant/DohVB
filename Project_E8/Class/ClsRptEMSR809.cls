VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR809"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR809"
Private Const SCREEN_ID As String = "EMSR809"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private sAPPROVE_DATE As String
Private Type TypeMachine

   No As String
   EQ_TYPE_CODE As String
   EQ_CAP_CODE As String
   EQ_TYPE_NAME As String
   EQ_CAP_NAME As String
   EQUIP_COUNT As String
   REASON_DISPOSAL_NAME As String
   EQ_NAME As String
End Type

Private mReport() As TypeMachine
Private mOverleyY As Double
Private Const CONST_FORMAT_HEADER_REPORT = "<60|^20|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE = "^10|^50|^10|^30" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = "^10|<50|^10|<30" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 9
Private Const CONST_NO = 0
Private Const CONST_EQ_TYPE_CODE = 1
Private Const CONST_EQ_CAP_CODE = 2
Private Const CONST_EQ_NAME = 3
Private Const CONST_EQUIP_COUNT = 4
Private Const CONST_REASON_DISPOSAL_NAME = 5
Private Const CONST_EQ_TYPE_NAME = 6
Private Const CONST_EQ_CAP_NAME = 7
Private Const CONST_APPROVE_DATE = 8

Private mTotal(0) As Double
Private Const CONST_MAX_ROW = 27
Private mCArray As CgrdArray
Private lngTextHeight As Long
Private mDefineAge As String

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
 Set mCArray = RHS
   Call mCArray.init(CONST_COL_COUNT)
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
   Call gErrhandler.LogError(MODULE_NAME, "SET_FormatPage")
   Err.Raise gErrhandler.LastErrNo, "SET_FormatPage", gErrhandler.LastErrMsg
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
Private Sub PrintHeaderReport()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String
Dim sCaption3 As String, sCaption4 As String
Dim sCaption5 As String
Dim sHeader As String

If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ในเงินทุน
   sCaption1 = gBudgetEquipType.NonGov_Desc & "ค่าเครื่องจักรกลของกรมทางหลวง"
Else
   sCaption1 = gBudgetEquipType.Gov_Desc & "ค่าเครื่องจักรกลของกรมทางหลวง"
End If
sCaption2 = "หน้าที่ " & mVSP.CurrentPage

sCaption3 = "รายงานสรุปจำนวนเครื่องจักรกลที่อนุมัติจำหน่าย  "
sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
sCaption5 = "อายุการใช้งานไม่เกิน " & mDefineAge & " เท่า ของอายุการใช้งานมาตรฐาน ครั้งที่" & mPara("TIMES_NO") & "/" & mPara("BUDGET_YEAR") & " วันที่อนุมัติ " & sAPPROVE_DATE

With mVSP
      
     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder
     
      mOverleyY = .currentY
      Call PrintHeaderGlobal(mVSP, sCaption1, sCaption3, GetServerUserDate(True), , , , "<28|^44|>28" & VSP_NEW_LINE)
      
'     .FontName = G_FONTNAMETOP
'     .FontSize = G_FONTSIZETOP  ' 16
'     .TableBorder = tbNone
'     '=================  New Line ==================
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption1
'     .FontSize = G_FONTSIZEHEADER  '14
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption2 & vbCrLf
'     '=================  New Line ==================
'     .FontSize = G_FONTSIZETOP  ' 16
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption3
'     .FontSize = G_FONTSIZEHEADER  '14
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption4 & vbCrLf
'      '=================  New Line ==================
'     .FontSize = G_FONTSIZETOP  ' 16
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption5 & vbCrLf
'
'      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "||;", mCol)
           .FontSize = G_FONTSIZETOP  ' 16
     .FontBold = True
      Call .AddTable("^20|^60|^20" & VSP_NEW_LINE, sHeader, "|" & sCaption5 & "|" & VSP_NEW_LINE, mCol)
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
   .FontSize = 14
   .FontBold = G_FONTBOLDHEADER
       
   .TableBorder = tbColumns
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   '########################  Line 1 ##################################
   
   sCaption = "ลำดับที่|รายการ|จำนวน|เหตุผล" & VSP_NEW_LINE
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol)
   
   '########################  Line 2 ##################################
   sCaption = "||คัน/เครื่อง|" & VSP_NEW_LINE
   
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

Private Function preview_report(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long

Dim in_TIMES_NO As String
Dim in_DISPOSAL_TYPE As String
Dim in_BUDGET_YEAR As String
Dim in_APPROVE_DATE As String

Dim out_EQ_TYPE_CODE As String
Dim out_EQ_CAP_CODE As String
Dim out_EQ_TYPE_NAME As String
Dim out_EQ_CAP_NAME As String
Dim out_EQUIP_COUNT As String
Dim out_REASON_DISPOSAL_NAME As String
Dim out_APPROVE_DATE As String

Dim lng_BUDGET_YEAR As Long
Dim lng_EQ_TYPE_NAME As Long
Dim lng_EQ_CAP_NAME As Long
Dim lng_EQUIP_COUNT As Long
Dim lng_REASON_DISPOSAL_NAME As Long
Dim lng_APPROVE_DATE As Long


Dim mServiceName As String
Dim blnEOF As Boolean

preview_report = False
in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
If mPara("APPROVE_DATE") <> "__/__/____" Then
      in_APPROVE_DATE = DateDMY2YMD(Trim$(mPara("APPROVE_DATE")))
   sAPPROVE_DATE = DateDMY2YMD(Trim$(mPara("APPROVE_DATE")))
   in_APPROVE_DATE = sAPPROVE_DATE
End If

'-->If Trim$(mPara("TYPE")) = "TYPE_ORG" Then  ' หน่วยงาน
'-->   in_SERVICE_OPTION = "1"
'-->   in_ORG_ID_FROM = Trim$(mPara("ORG_ID_FROM"))
'-->   in_ORG_ID_TO = Trim$(mPara("ORG_ID_TO"))
'-->   in_EQ_TYPE_CODE_FROM = ""
'-->in_EQ_TYPE_CODE_TO = ""
'-->Else
'-->   in_SERVICE_OPTION = "2"
'-->   in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
'-->   in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
'-->   in_ORG_ID_FROM = ""
'-->   in_ORG_ID_TO = ""
'-->End If

If Not GetDefineAge Then GoTo BEFORE_EXIT

in_TIMES_NO = Trim$(mPara("TIMES_NO"))
in_DISPOSAL_TYPE = Trim$(mPara("DISPOSAL_TYPE"))

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If in_APPROVE_DATE <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "APPROVE_DATE", in_APPROVE_DATE) Then GoTo BEFORE_EXIT
End If
If Not SASDAddVar(gSaSc, pSASD, "TIMES_NO", in_TIMES_NO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_TYPE", in_DISPOSAL_TYPE) Then GoTo BEFORE_EXIT

mServiceName = "E8_RepEMSR809"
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

out_EQ_TYPE_CODE = SASDGetValue(gSaSc, rcode, "EQ_TYPE_CODE")
out_EQ_CAP_CODE = SASDGetValue(gSaSc, rcode, "EQ_CAP_CODE")
out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
out_EQ_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
out_EQUIP_COUNT = SASDGetValue(gSaSc, rcode, "EQUIP_COUNT")
out_REASON_DISPOSAL_NAME = SASDGetValue(gSaSc, rcode, "REASON_DISPOSAL_NAME")
out_APPROVE_DATE = SASDGetValue(gSaSc, rcode, "APPROVE_DATE")


lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
ReDim pData(CONST_COL_COUNT - 1) As String
ReDim mReport(1) As TypeMachine

lng_BUDGET_YEAR = 1: lng_EQ_TYPE_NAME = 1: lng_EQ_CAP_NAME = 1
lng_EQUIP_COUNT = 1: lng_REASON_DISPOSAL_NAME = 1: lng_APPROVE_DATE = 1

Call SET_FormatPage
pData(CONST_APPROVE_DATE) = GetParam(out_APPROVE_DATE, lng_APPROVE_DATE, blnEOF)
'sAPPROVE_DATE = ThaiDate(Trim$(pData(CONST_APPROVE_DATE)))
If mPara("APPROVE_DATE") <> gConstMskDate Then
   sAPPROVE_DATE = ThaiShortDate(DateDMY2YMD(Trim$(mPara("APPROVE_DATE"))))
Else
   sAPPROVE_DATE = ThaiShortDate(Trim$(pData(CONST_APPROVE_DATE)))
End If

mVSP.newlineSymbol = VSP_NEW_LINE
mVSP.TableSep = VSP_TABLE_SEP
mVSP.StartDoc
mVSP.FontName = G_FONTNAMEDETAIL
mVSP.FontSize = 14 'G_FONTSIZEDETAIL
mVSP.FontBold = G_FONTBOLDDETAIL

For i = 1 To lngRowCount

   pData(CONST_NO) = i
   pData(CONST_EQ_TYPE_NAME) = Trim$(GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF))
   pData(CONST_EQ_CAP_NAME) = Trim$(GetParam(out_EQ_CAP_NAME, lng_EQ_CAP_NAME, blnEOF))
   pData(CONST_EQ_NAME) = Trim$(pData(CONST_EQ_TYPE_NAME) & "  " & pData(CONST_EQ_CAP_NAME))
   pData(CONST_EQUIP_COUNT) = GetParam(out_EQUIP_COUNT, lng_EQUIP_COUNT, blnEOF)
   pData(CONST_REASON_DISPOSAL_NAME) = GetParam(out_REASON_DISPOSAL_NAME, lng_REASON_DISPOSAL_NAME, blnEOF)
   

   Call GetData(pData)
   Call PrintDetail(i)
Next
Call PrintTotal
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
   '-->mReport(0).EQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
   '-->mReport(0).EQ_CAP_CODE = mReport(1).EQ_CAP_CODE
   mReport(0).EQ_NAME = mReport(1).EQ_NAME
   mReport(0).EQUIP_COUNT = mReport(1).EQUIP_COUNT
   mReport(0).REASON_DISPOSAL_NAME = mReport(1).REASON_DISPOSAL_NAME


   
   mReport(1).No = pData(CONST_NO)
   mReport(1).EQ_NAME = pData(CONST_EQ_NAME)
   mReport(1).EQUIP_COUNT = pData(CONST_EQUIP_COUNT)
   mReport(1).REASON_DISPOSAL_NAME = pData(CONST_REASON_DISPOSAL_NAME)
  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub
Private Sub PrintDetail(ByVal Index As Long)
On Error GoTo ErrHandle
Dim sCaption As String
Dim sDetail As String
Dim sHeader As String
Dim StartY As Long
Dim tblBorder As TableBorderSettings
Dim lngMaxRow As Long

lngMaxRow = val(mVSP.CurrentPage) * val(CONST_MAX_ROW)

If Index > lngMaxRow Then   'check ว่า จำนวน record มากกว่าในแต่ละหน้าหรือยัง
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.NewPage
End If

tblBorder = mVSP.TableBorder
mVSP.TableBorder = tbColumns
If Index = 1 Then  '  แถวแรก
   StartY = mVSP.currentY
   'Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||;", mCol)
   'lngTextHeight = mVSP.currentY - StartY   ' เก็บความสูงของ text
Else

   If Trim$(mReport(0).EQ_TYPE_CODE) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
   
      Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption, mCol)
      
   End If
   
End If
StartY = mVSP.currentY

sDetail = mReport(1).No & "|" & mReport(1).EQ_NAME & "|"
sDetail = sDetail & mReport(1).EQUIP_COUNT & "|" & mReport(1).REASON_DISPOSAL_NAME & "|" & VSP_NEW_LINE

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

mVSP.FontSize = 12
mVSP.FontBold = False
Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, sHeader, sDetail, mCol)

mVSP.TableBorder = tblBorder
'If Index = 1 Then lngTextHeight = mVSP.currentY - StartY   ' เก็บความสูงของ text

mVSP.DrawLine mVSP.MarginLeft, StartY, mVSP.MarginLeft, mVSP.currentY
mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, StartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY

mTotal(0) = mTotal(0) + val(Format_Number(mReport(1).EQUIP_COUNT, 2, True))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderCondition()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String
Dim sHeader As String

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   
   .TableBorder = tbNone
   .FontSize = G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   
   '-->If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
   '-->   sCaption1 = "เงื่อนไข : หน่วยงาน จาก : " & Trim$(mPara("ORG_CODE_FROM")) & " : " & Trim$(mPara("ORG_NAME_FROM"))
   '-->   sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("ORG_CODE_TO")) & " : " & Trim$(mPara("ORG_NAME_TO"))
   '-->   sCaption2 = "แบ่งตาม : หน่วยงาน"
   '-->Else
   '-->   sCaption1 = "เงื่อนไข : รหัสประเภทเครื่องจักรกล จาก : " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & " : " & Trim$(mPara("EQ_TYPE_NAME_FROM"))
   '-->   sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("EQ_TYPE_CODE_TO")) & " : " & Trim$(mPara("EQ_TYPE_NAME_TO"))
   '-->   sCaption2 = "แบ่งตาม : รหัสประเภทเครื่องจักรกล"
   '-->End If
   
   'Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption1 & "||;", mCol)
  ' Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption2 & "||;", mCol)
   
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

Private Sub PrintTotal()
On Error GoTo ErrHandle
Dim sDetail As String
Dim sHeader As String
Dim StartY As Long
Dim tblBorder As TableBorderSettings
Dim sTotal As String

mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'-----
tblBorder = mVSP.TableBorder
mVSP.TableBorder = tbColumns
'-----
mVSP.FontSize = 14
mVSP.FontBold = True
sTotal = Space(45) & "รวมทั้งสิ้น"
sDetail = "|" & sTotal & " |" & mTotal(0) & "|" & VSP_NEW_LINE

If lngTextHeight + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
   mVSP.NewPage
End If
StartY = mVSP.currentY
Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, sHeader, sDetail, mCol)


mVSP.DrawLine mVSP.MarginLeft, StartY, mVSP.MarginLeft, mVSP.currentY
mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, StartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY


   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub
