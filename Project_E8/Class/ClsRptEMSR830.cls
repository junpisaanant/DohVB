VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR830"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR830"
Private Const SCREEN_ID As String = "EMSR830"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private mLineDiff As Double
Private mOverleyY As Double
Private iNo As Long

Private Type TypeMachine
No As String
BUDGET_EQUIP_TYPE As String
BUDGET_YEAR As String
EQ_TYPE_CODE As String
EQ_CAP_CODE As String
EQUIP_NAME As String
CNT_IS_SELL_NOT_CHANG_PRICE As String
CNT_IS_SELL_CHANG_PRICE As String
CNT_IS_NOT_SELL As String
OFFICER_OPINION As String
End Type

Private mReport() As TypeMachine

Private Const CONST_FORMAT_HEADER_REPORT = "<60|^20|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE

Private Const CONST_FORMAT_HEADER3_TABLE = "^8|^41|^13|^13|^9|^9|^15" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = "^8|<41|>13|>13|>9|>9|<15" & VSP_NEW_LINE
Private Const CONST_FORMAT_SUMMARY_TABLE = "^8|^41|>13|>13|>9|>9|<15" & VSP_NEW_LINE
Private Const CONST_FORMAT_COMMENT = "<50|^50" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION = "<100" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 10
Private Const CONST_BUDGET_EQUIP_TYPE = 0
Private Const CONST_BUDGET_YEAR = 1
Private Const CONST_EQ_TYPE_CODE = 2
Private Const CONST_EQ_CAP_CODE = 3
Private Const CONST_EQUIP_NAME = 4
Private Const CONST_CNT_IS_SELL_NOT_CHANG_PRICE = 5
Private Const CONST_CNT_IS_SELL_CHANG_PRICE = 6
Private Const CONST_CNT_IS_NOT_SELL = 7
Private Const CONST_OFFICER_OPINION = 8
Private Const CONST_NO = 9

Private mTotal() As Double
Private mSumTotal() As Double
Private Const CONST_MAX_ROW = 25
Private mCArray As CgrdArray
Private lngTextHeight As Long
Private mDefineAge As String

Private lngStartCurrentX As Double
Private lngStartCurrentY As Double
Private mblLastPage As Boolean
Private mOrgTask As String
Private mBUDGET_EQUIP_TYPE As String
Private mBUDGET_YEAR As String
Private mEQ_TYPE_CODE As String
Private mEQ_CAP_CODE As String
Private mEQUIP_NAME As String
Private mCNT_IS_SELL_NOT_CHANG_PRICE As String
Private mCNT_IS_SELL_CHANG_PRICE As String
Private mCNT_IS_NOT_SELL As String
Private mOFFICER_OPINION As String
Private mPrintOrgTaskMaintenance As Boolean
Private mPrintOrgTaskConstract As Boolean
Private Sub Class_Initialize()
On Error GoTo ErrHandle
   mLineDiff = 400 'font 14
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
'Comment out detail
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
Dim strFormat As String
Dim startOfLineY As Double

startOfLineY = 2700
mVSP.currentX = mVSP.MarginLeft
mVSP.currentY = mVSP.PageHeight - (mVSP.MarginBottom + mLineDiff)
   strFormat = "^!5|<!48|^!5|^!5|<!1|<!10|<!1|<!15|^!10|>!5" & VSP_NEW_LINE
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
   Call PrintHeaderReport(mOrgTask)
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
Private Sub PrintHeaderReport(ByVal ORG_TASK As String)
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String
Dim sCaption3 As String, sCaption4 As String
Dim sCaption5 As String
Dim sCondition As String
Dim sHeader As String
Dim StartCurX As Long
Dim StartCurY As Long
Dim CurX As Long
Dim curY As Long
StartCurX = 752
StartCurY = 720
sCaption1 = "รายงานสรุปเครื่องจักรกลที่เสนอให้พิจารณาในการประชุม"
sCaption2 = "หน้าที่ " & mVSP.CurrentPage
sCaption3 = "คณะกรรมการพิจารณาการจำหน่ายฯ "
If mPara("TIMES_NO") <> "" Then
   sCaption3 = sCaption3 & "ครั้งที่" & mPara("TIMES_NO") & "/"
End If
 sCaption3 = sCaption3 & mPara("BUDGET_YEAR")
sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
With mVSP
'*******************************เก็บค่า*********************
     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder

'***********************************************************
      
      mOverleyY = .currentY
      Call PrintHeaderGlobal(mVSP, sCaption1, sCaption3, GetServerUserDate(True), , , , "<25|^50|>25" & VSP_NEW_LINE)
      
      
      .FontSize = 14
     .FontBold = False
     sCondition = ""
     sCondition = "เงื่อนไข : "
   
   If Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "" Then
         sCondition = sCondition & "รหัสประเภทเครื่องจักรกล จาก " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & ":" & Trim$(mPara("EQ_NAME_FROM"))
      If Trim$(mPara("EQ_TYPE_CODE_TO")) <> "" Then
         sCondition = sCondition & " ถึง " & Trim$(mPara("EQ_TYPE_CODE_TO")) & ":" & Trim$(mPara("EQ_NAME_TO"))
      End If
   End If


.StartTable
     sCondition = sCondition & "|" & VSP_NEW_LINE
        .TableBorder = tbNone
     Call .AddTable(CONST_FORMAT_CONDITION, sHeader, sCondition, mCol)
.EndTable
      
      CurX = .currentX
      curY = .currentY - 675
'     .FontName = G_FONTNAMETOP
'     .FontSize = G_FONTSIZETOP  ' 16
'     .TableBorder = tbNone
'     .FontUnderline = False
'
'     '=================  New Line ==================
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .currentX = StartCurX       'กำหนดจุดเริ่มต้นของ x
'     .currentY = StartCurY       'กำหนดจุดเริ่มต้นของ y
'     .Text = sCaption1
'     .FontSize = G_FONTSIZEHEADER  '12
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption2 & vbCrLf
'     '=================  New Line ==================
'     .FontSize = G_FONTSIZETOP  ' 16
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption3
'     .FontSize = G_FONTSIZEHEADER  '12
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption4 & vbCrLf
'      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "||;", mCol)
'***************************คืนค่า*****************************
     .FontSize = lngFSize
     .FontBold = blnFBold
     .TableBorder = tblBorder
     .currentX = CurX
     .currentY = curY
'**************************************************************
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
Dim sYear As String
Dim lngstartY As Long
Dim lngLineSpacing As Long
Dim strFormat As String

sYear = mPara("BUDGET_YEAR")
If Len(sYear) = 4 Then
   sYear = Mid(sYear, 3, 2)
End If
With mVSP
   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
.Text = vbNewLine & vbNewLine
   lngstartY = 1890
   lngLineSpacing = .LineSpacing
   .FontName = G_FONTNAMEHEADER
   .FontSize = G_FONTSIZEPAGEDATE_S
   .FontBold = G_FONTBOLDTOP
   .TableBorder = tbAll
   '.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   '########################  Line 1 ##################################
   'strFormat = "^30|^49|^21;"
   Call .StartTable
      sCaption = "รหัส" & vbCrLf & "ประเภท|ชื่อประเภทเครื่องจักรกล|||ควรระงับ|ทั้งหมด|เหตุผล " & VSP_NEW_LINE
      Call .AddTable(CONST_FORMAT_HEADER3_TABLE, "", sCaption, mCol)
      sCaption = "||ไม่ปรับราคา|ปรับราคา|||" & VSP_NEW_LINE
      Call .AddTable(CONST_FORMAT_HEADER3_TABLE, "", sCaption, mCol)

      Call .TableCell(2, tcColSpan, 1, 3)
      
      Call .TableCell(2, tcRowSpan, 1, 1)
      Call .TableCell(2, tcRowSpan, 1, 2)
      Call .TableCell(2, tcRowSpan, 1, 5)
      Call .TableCell(2, tcRowSpan, 1, 6)
      Call .TableCell(2, tcRowSpan, 1, 7)
      
      Call .TableCell("ควรจำหน่าย", tcText, 1, 3)
      Call .TableCell("รหัส" & vbCrLf & "ประเภท", tcText, 1, 1)
      Call .TableCell("ชื่อประเภทเครื่องจักรกล", tcText, 1, 2)
      Call .TableCell("ควรระงับ", tcText, 1, 5)
      Call .TableCell("ทั้งหมด", tcText, 1, 6)
      Call .TableCell("เหตุผล", tcText, 1, 7)
   Call .EndTable
'   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.MarginLeft, mVSP.currentY
'   .DrawLine mVSP.PageWidth - mVSP.MarginRight, lngstartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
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

Dim out_BUDGET_EQUIP_TYPE As String
Dim out_BUDGET_YEAR As String
Dim out_EQ_TYPE_CODE As String
Dim out_EQ_CAP_CODE As String
Dim out_EQUIP_NAME As String
Dim out_CNT_IS_SELL_NOT_CHANG_PRICE As String
Dim out_CNT_IS_SELL_CHANG_PRICE As String
Dim out_CNT_IS_NOT_SELL As String
Dim out_OFFICER_OPINION As String

Dim lng_BUDGET_EQUIP_TYPE As Long
Dim lng_BUDGET_YEAR As Long
Dim lng_EQ_TYPE_CODE As Long
Dim lng_EQ_CAP_CODE As Long
Dim lng_EQUIP_NAME As Long
Dim lng_CNT_IS_SELL_NOT_CHANG_PRICE As Long
Dim lng_CNT_IS_SELL_CHANG_PRICE As Long
Dim lng_CNT_IS_NOT_SELL As Long
Dim lng_OFFICER_OPINION As Long
Dim mServiceName As String
Dim in_BUDGET_YEAR As String
Dim in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String
Dim in_TIME_NO As String

Dim blnEOF As Boolean
preview_report = False
   in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
   in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
   in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
   in_TIME_NO = Trim$(mPara("TIMES_NO"))
   If Not GetDefineAge Then GoTo BEFORE_EXIT
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", in_TIME_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   
   mServiceName = "E8_RepEMSR830"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
      'GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   out_BUDGET_EQUIP_TYPE = SASDGetValue(gSaSc, rcode, "BUDGET_EQUIP_TYPE")
   out_BUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   out_EQ_TYPE_CODE = SASDGetValue(gSaSc, rcode, "EQ_TYPE_CODE")
   out_EQ_CAP_CODE = SASDGetValue(gSaSc, rcode, "EQ_CAP_CODE")
   out_EQUIP_NAME = SASDGetValue(gSaSc, rcode, "EQUIP_NAME")
   out_CNT_IS_SELL_NOT_CHANG_PRICE = SASDGetValue(gSaSc, rcode, "CNT_APPR_NOT_CHANG_VALUE")
   out_CNT_IS_SELL_CHANG_PRICE = SASDGetValue(gSaSc, rcode, "CNT_APPR_CHANG_VALUE")
   out_CNT_IS_NOT_SELL = SASDGetValue(gSaSc, rcode, "CNT_NOT_APPR")
   out_OFFICER_OPINION = SASDGetValue(gSaSc, rcode, "OFFICER_OPINION")
   lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim mReport(1) As TypeMachine
   lng_BUDGET_EQUIP_TYPE = 1
   lng_BUDGET_YEAR = 1
   lng_EQ_TYPE_CODE = 1
   lng_EQ_CAP_CODE = 1
   lng_EQUIP_NAME = 1
   lng_CNT_IS_SELL_NOT_CHANG_PRICE = 1
   lng_CNT_IS_SELL_CHANG_PRICE = 1
   lng_CNT_IS_NOT_SELL = 1
   lng_OFFICER_OPINION = 1
   Call SET_FormatPage
   mBUDGET_EQUIP_TYPE = Trim$(GetParam(out_BUDGET_EQUIP_TYPE, 1, blnEOF))
   mBUDGET_YEAR = Trim$(GetParam(out_BUDGET_YEAR, 1, blnEOF))
   mEQ_TYPE_CODE = Trim$(GetParam(out_EQ_TYPE_CODE, 1, blnEOF))
   mEQ_CAP_CODE = Trim$(GetParam(out_EQ_CAP_CODE, 1, blnEOF))
   mEQUIP_NAME = Trim$(GetParam(out_EQUIP_NAME, 1, blnEOF))
   mCNT_IS_SELL_NOT_CHANG_PRICE = Format_Number(Trim$(GetParam(out_CNT_IS_SELL_NOT_CHANG_PRICE, 1, blnEOF)))
   mCNT_IS_SELL_CHANG_PRICE = Format_Number(Trim$(GetParam(out_CNT_IS_SELL_CHANG_PRICE, 1, blnEOF)))
   mCNT_IS_NOT_SELL = Format_Number(Trim$(GetParam(out_CNT_IS_NOT_SELL, 1, blnEOF)))
   mOFFICER_OPINION = Trim$(GetParam(out_OFFICER_OPINION, 1, blnEOF))
  
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 14 'G_FONTSIZEDETAIL
   mVSP.FontBold = G_FONTBOLDDETAIL
   ReDim mTotal(CONST_CNT_IS_SELL_NOT_CHANG_PRICE To CONST_OFFICER_OPINION) As Double
   ReDim mSumTotal(CONST_CNT_IS_SELL_NOT_CHANG_PRICE To CONST_OFFICER_OPINION) As Double
   For i = 1 To lngRowCount
      pData(CONST_NO) = i
      pData(CONST_BUDGET_EQUIP_TYPE) = Trim$(GetParam(out_BUDGET_EQUIP_TYPE, lng_BUDGET_EQUIP_TYPE, blnEOF))
      pData(CONST_BUDGET_YEAR) = Trim$(GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF))
      pData(CONST_EQ_TYPE_CODE) = Trim$(GetParam(out_EQ_TYPE_CODE, lng_EQ_TYPE_CODE, blnEOF))
      pData(CONST_EQ_CAP_CODE) = Trim$(GetParam(out_EQ_CAP_CODE, lng_EQ_CAP_CODE, blnEOF))
      pData(CONST_EQUIP_NAME) = Format_Number(Trim$(GetParam(out_EQUIP_NAME, lng_EQUIP_NAME, blnEOF)), 0, True)
      pData(CONST_CNT_IS_SELL_NOT_CHANG_PRICE) = Format_Number(Trim$(GetParam(out_CNT_IS_SELL_NOT_CHANG_PRICE, lng_CNT_IS_SELL_NOT_CHANG_PRICE, blnEOF)), 0, True)
      pData(CONST_CNT_IS_SELL_CHANG_PRICE) = Format_Number(Trim$(GetParam(out_CNT_IS_SELL_CHANG_PRICE, lng_CNT_IS_SELL_CHANG_PRICE, blnEOF)), 0, True)
      pData(CONST_CNT_IS_NOT_SELL) = Format_Number(Trim$(GetParam(out_CNT_IS_NOT_SELL, lng_CNT_IS_NOT_SELL, blnEOF)), 0, True)
      pData(CONST_OFFICER_OPINION) = Trim$(GetParam(out_OFFICER_OPINION, lng_OFFICER_OPINION, blnEOF))
     
      Call GetData(pData)
      Call PrintDetail(i)
   Next
   Call PrintTotal
   Call PrintSumTotal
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

Private Sub PrintDetail(ByVal Index As Long)
On Error GoTo ErrHandle
Dim sCaption As String
Dim sDetail As String
Dim sHeader As String
Dim StartY As Long
Dim blank As String
Dim i As Long
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
blank = ""

   lngFSize = mVSP.FontSize
   blnFBold = mVSP.FontBold
   tblBorder = tbAll
   
   mVSP.TableBorder = tblBorder
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 12 'G_FONTSIZEDETAIL
   mVSP.FontBold = G_FONTBOLDDETAIL
   StartY = 5500
   sDetail = mReport(1).EQ_TYPE_CODE & "-" & mReport(1).EQ_CAP_CODE & "|" & mReport(1).EQUIP_NAME & "|"
   sDetail = sDetail & mReport(1).CNT_IS_SELL_NOT_CHANG_PRICE & "|" & mReport(1).CNT_IS_SELL_CHANG_PRICE & "|" & mReport(1).CNT_IS_NOT_SELL & "|"
   sDetail = sDetail & val(mReport(1).CNT_IS_SELL_NOT_CHANG_PRICE) + val(mReport(1).CNT_IS_SELL_CHANG_PRICE) + val(mReport(1).CNT_IS_NOT_SELL) & "|"
   sDetail = sDetail & mReport(1).OFFICER_OPINION & "|" & VSP_NEW_LINE

   mEQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
   mEQ_CAP_CODE = mReport(1).EQ_CAP_CODE
   mEQUIP_NAME = mReport(1).EQUIP_NAME
   mCNT_IS_SELL_NOT_CHANG_PRICE = mReport(1).CNT_IS_SELL_NOT_CHANG_PRICE
   mCNT_IS_SELL_CHANG_PRICE = mReport(1).CNT_IS_SELL_CHANG_PRICE
   mCNT_IS_NOT_SELL = mReport(1).CNT_IS_NOT_SELL
   mOFFICER_OPINION = mReport(1).OFFICER_OPINION
  
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + mLineDiff))
   Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
   
   mTotal(CONST_CNT_IS_SELL_NOT_CHANG_PRICE) = mTotal(CONST_CNT_IS_SELL_NOT_CHANG_PRICE) + val(mCNT_IS_SELL_NOT_CHANG_PRICE)
   mTotal(CONST_CNT_IS_SELL_CHANG_PRICE) = mTotal(CONST_CNT_IS_SELL_CHANG_PRICE) + val(mCNT_IS_SELL_CHANG_PRICE)
   mTotal(CONST_CNT_IS_NOT_SELL) = mTotal(CONST_CNT_IS_NOT_SELL) + val(mCNT_IS_NOT_SELL)
   mTotal(CONST_OFFICER_OPINION) = mTotal(CONST_OFFICER_OPINION) + val(mCNT_IS_NOT_SELL) + val(mCNT_IS_SELL_CHANG_PRICE) + val(mCNT_IS_SELL_NOT_CHANG_PRICE)

   
   mVSP.FontSize = lngFSize
   mVSP.FontBold = blnFBold
   mVSP.TableBorder = tblBorder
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
   mReport(0).BUDGET_EQUIP_TYPE = mReport(1).BUDGET_EQUIP_TYPE
   mReport(0).BUDGET_YEAR = mReport(1).BUDGET_YEAR
   mReport(0).EQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
   mReport(0).EQ_CAP_CODE = mReport(1).EQ_CAP_CODE
   mReport(0).EQUIP_NAME = mReport(1).EQUIP_NAME
   mReport(0).CNT_IS_SELL_NOT_CHANG_PRICE = mReport(1).CNT_IS_SELL_NOT_CHANG_PRICE
   mReport(0).CNT_IS_SELL_CHANG_PRICE = mReport(1).CNT_IS_SELL_CHANG_PRICE
   mReport(0).CNT_IS_NOT_SELL = mReport(1).CNT_IS_NOT_SELL
   mReport(0).OFFICER_OPINION = mReport(1).OFFICER_OPINION
   mReport(1).BUDGET_EQUIP_TYPE = pData(CONST_BUDGET_EQUIP_TYPE)
   mReport(1).BUDGET_YEAR = pData(CONST_BUDGET_YEAR)
   mReport(1).EQ_TYPE_CODE = pData(CONST_EQ_TYPE_CODE)
   mReport(1).EQ_CAP_CODE = pData(CONST_EQ_CAP_CODE)
   mReport(1).EQUIP_NAME = pData(CONST_EQUIP_NAME)
   mReport(1).CNT_IS_SELL_NOT_CHANG_PRICE = pData(CONST_CNT_IS_SELL_NOT_CHANG_PRICE)
   mReport(1).CNT_IS_SELL_CHANG_PRICE = pData(CONST_CNT_IS_SELL_CHANG_PRICE)
   mReport(1).CNT_IS_NOT_SELL = pData(CONST_CNT_IS_NOT_SELL)
   mReport(1).OFFICER_OPINION = pData(CONST_OFFICER_OPINION)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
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
      .currentY = mVSP.PageHeight - (mVSP.MarginBottom + lngTextHeight + 300)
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

Private Sub PrintSumTotal()
On Error GoTo ErrHandle
   Dim sDetail As String
   Dim sHeader As String
   Dim StartY As Long
   Dim blnFBold As Boolean
   Dim lngFSize As Long
   Dim tblBorder As TableBorderSettings


   lngFSize = mVSP.FontSize
   blnFBold = mVSP.FontBold
   tblBorder = tbAll
   mVSP.TableBorder = tblBorder
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 12 'G_FONTSIZEDETAIL
   mVSP.FontBold = G_SRH_FONTBOLDTOP
   sDetail = "|รวมทั้งสิ้น|" & Format_Number(mSumTotal(CONST_CNT_IS_SELL_NOT_CHANG_PRICE), 0, True) & "|" & Format_Number(mSumTotal(CONST_CNT_IS_SELL_CHANG_PRICE), 0, True) & "|" & Format_Number(mSumTotal(CONST_CNT_IS_NOT_SELL), 0, True) & "|" & Format_Number(mSumTotal(CONST_OFFICER_OPINION), 0, True) & "|" & VSP_NEW_LINE
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_SUMMARY_TABLE, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + mLineDiff))
  
   With mVSP
      .StartTable
      Call .AddTable(CONST_FORMAT_SUMMARY_TABLE, "", sDetail, mCol)
      Call .TableCell(2, tcColSpan, 1, 1)
      Call .TableCell("รวมทั้งสิ้น", tcText, 1, 1)
      .EndTable
   End With
  
   mVSP.FontSize = lngFSize
   mVSP.FontBold = blnFBold
   mVSP.TableBorder = tblBorder
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTotal()
On Error GoTo ErrHandle
Dim sDetail As String
Dim sHeader As String
Dim StartY As Long
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim i As Long
   For i = CONST_CNT_IS_SELL_NOT_CHANG_PRICE To CONST_OFFICER_OPINION
      mSumTotal(i) = mSumTotal(i) + mTotal(i)
   Next i
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub


