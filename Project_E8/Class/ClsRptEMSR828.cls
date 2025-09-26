VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR828"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR828"
Private Const SCREEN_ID As String = "EMSR828"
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
ORG_FULLCODE As String
Org_Name As String
BUDGET_YEAR As String
TIMES_NO As String
EQ_TYPE_CODE As String
EQ_CAP_CODE As String
EQUIP_NAME As String
Cnt As String
End Type

Private mReport() As TypeMachine

Private Const CONST_FORMAT_HEADER_REPORT = "<60|^20|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE

Private Const CONST_FORMAT_HEADER3_TABLE = "^7|^13|^30|^12|^38|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = "^7|^13|<30|^12|<38|>10" & VSP_NEW_LINE
Private Const CONST_FORMAT_SUMMARY_TABLE = "^7|^13|^30|^12|^38|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_COMMENT = "<50|^50" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION = "<100" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 14
Private Const CONST_ORG_FULLCODE = 0
Private Const CONST_ORG_NAME = 1
Private Const CONST_BUDGET_YEAR = 2
Private Const CONST_TIMES_NO = 3
Private Const CONST_EQ_TYPE_CODE = 4
Private Const CONST_EQ_CAP_CODE = 5
Private Const CONST_EQUIP_NAME = 6
Private Const CONST_CNT = 7
Private Const CONST_NO = 8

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

Private mORG_FULLCODE As String
Private mOrg_Name As String
Private mBUDGET_YEAR As String
Private mTIMES_NO As String
Private mEQ_TYPE_CODE As String
Private mEQ_CAP_CODE As String
Private mEQUIP_NAME As String
Private mCNT As String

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
'      If Trim$(mReport(0).ORG_TASK) = Trim$(mReport(1).ORG_TASK) Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
'      End If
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
'      If Trim$(mReport(0).ORG_TASK) = Trim$(mReport(1).ORG_TASK) Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
'      End If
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
Dim sCaption3 As String, sCaption4 As String, sCaption5 As String
Dim sCondition As String
Dim sHeader As String
Dim StartCurX As Long
Dim StartCurY As Long
Dim CurX As Long
Dim curY As Long
StartCurX = 752
StartCurY = 720


   sCaption1 = "รายงานสรุปจำนวนเครื่องจักรกลที่อนุมัติจำหน่าย ที่ยังไม่"

sCaption2 = "หน้าที่ " & mVSP.CurrentPage
sCaption3 = "ดำเนินการขายทอดตลาด"
sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
sCaption5 = "ปีงบประมาณ " & mPara("BUDGET_YEAR")
If mPara("TIMES_NO") <> "" Then
   sCaption5 = sCaption5 & " ครั้งที่ " & mPara("TIMES_NO")
End If
With mVSP
'*******************************เก็บค่า*********************
     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder

'***********************************************************
       mOverleyY = .currentY
      Call PrintHeaderGlobal(mVSP, sCaption1, sCaption3 & vbCrLf & sCaption5, GetServerUserDate(True), , , , "<28|^44|>28" & VSP_NEW_LINE)
      
'      in_ORG_CODE_FROM = Trim$(mPara("ORG_CODE_SCODE_FROM"))
'   If in_ORG_CODE_FROM <> "" Then
'      in_ORG_CODE_FROM = Replace(Trim$(mPara("ORG_CODE_SCODE_FROM")), "-", "")
'      in_ORG_CODE_FROM = Replace(in_ORG_CODE_FROM, "-", "")
'   End If
'   in_ORG_CODE_TO = Trim$(mPara("ORG_CODE_SCODE_TO"))
'   If in_ORG_CODE_TO <> "" Then
'      in_ORG_CODE_TO = Replace(Trim$(mPara("ORG_CODE_SCODE_TO")), "-", "")
'      in_ORG_CODE_TO = Replace(in_ORG_CODE_TO, "-", "")
'   End If
'   in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
'   in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
      
      .FontSize = 14
     .FontBold = False
     sCondition = ""
     sCondition = "เงื่อนไข : "

   If Trim$(mPara("ORG_CODE_SCODE_FROM")) <> "" Then
         sCondition = sCondition & "ศูนย์เครื่องจักรกล จาก " & Trim$(mPara("ORG_CODE_SCODE_FROM")) & ":" & Trim$(mPara("ORG_NAME_FROM"))
      If Trim$(mPara("ORG_CODE_SCODE_TO")) <> "" Then
         sCondition = sCondition & " ถึง " & Trim$(mPara("ORG_CODE_SCODE_TO")) & ":" & Trim$(mPara("ORG_NAME_TO"))
      End If
   End If
   
   If Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "" Then
         sCondition = sCondition & vbCrLf & " รหัสประเภทเครื่องจักรกล จาก " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & ":" & Trim$(mPara("EQ_NAME_FROM"))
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
     curY = .currentY - 950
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
'
'     '=================  New Line ==================
'     .FontSize = G_FONTSIZETOP  ' 16
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption5
'      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "||;", mCol)
'***************************คืนค่า*****************************
'     .FontSize = G_FONTSIZETOP  ' 16
'     .FontBold = True
'      Call .AddTable("^20|^60|^20;", sHeader, "|" & sCaption5 & "|;", mCol)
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
.Text = vbNewLine & vbNewLine & vbNewLine
   lngstartY = 1890
   lngLineSpacing = .LineSpacing
   .FontName = G_FONTNAMEHEADER
   .FontSize = G_FONTSIZEPAGEDATE_S
   .FontBold = G_FONTBOLDHEADER
   .TableBorder = tbAll
   '.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   '########################  Line 1 ##################################
   'strFormat = "^30|^49|^21;"
   Call .StartTable
      sCaption = "ลำดับ|รหัสศูนย์" & vbCrLf & "เครื่องจักรกล|ศูนย์เครื่องจักรกล|ครั้งที่/" & vbCrLf & "ปีงบประมาณ|ชื่อประเภทเครื่องจักรกล|จำนวนคัน/เครื่อง" & VSP_NEW_LINE
      Call .AddTable(CONST_FORMAT_HEADER3_TABLE, "", sCaption, mCol)
   Call .EndTable
'   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.MarginLeft, mVSP.currentY
'   .DrawLine mVSP.PageWidth - mVSP.MarginRight, lngstartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'   .LineSpacing = lngLineSpacing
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
Dim out_ORG_FULLCODE As String
Dim out_ORG_NAME As String
Dim out_BUDGET_YEAR As String
Dim out_TIMES_NO As String
Dim out_EQ_TYPE_CODE As String
Dim out_EQ_CAP_CODE As String
Dim out_EQUIP_NAME As String
Dim out_CNT As String

Dim lng_ORG_FULLCODE As Long
Dim lng_ORG_NAME As Long
Dim lng_BUDGET_YEAR As Long
Dim lng_TIMES_NO As Long
Dim lng_EQ_TYPE_CODE As Long
Dim lng_EQ_CAP_CODE As Long
Dim lng_EQUIP_NAME As Long
Dim lng_CNT As Long

Dim mServiceName As String
Dim in_BUDGET_EQUIP_TYPE As String
Dim in_BUDGET_YEAR As String
Dim in_TIMES_NO As String
Dim in_ORG_CODE_FROM As String
Dim in_ORG_CODE_TO As String
Dim in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String
Dim in_ORDER_FLAG As String

Dim blnEOF As Boolean
preview_report = False
   in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
   in_ORG_CODE_FROM = Trim$(mPara("ORG_CODE_SCODE_FROM"))
   If in_ORG_CODE_FROM <> "" Then
      in_ORG_CODE_FROM = Replace(Trim$(mPara("ORG_CODE_SCODE_FROM")), "-", "")
      in_ORG_CODE_FROM = Replace(in_ORG_CODE_FROM, "-", "")
   End If
   in_ORG_CODE_TO = Trim$(mPara("ORG_CODE_SCODE_TO"))
   If in_ORG_CODE_TO <> "" Then
      in_ORG_CODE_TO = Replace(Trim$(mPara("ORG_CODE_SCODE_TO")), "-", "")
      in_ORG_CODE_TO = Replace(in_ORG_CODE_TO, "-", "")
   End If
   in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
   in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
   in_TIMES_NO = Trim$(mPara("TIMES_NO"))
   in_ORDER_FLAG = Trim$(mPara("ORDER_FLAG"))
   
   If Not GetDefineAge Then GoTo BEFORE_EXIT
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TIMES_NO", in_TIMES_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", in_ORG_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", in_ORG_CODE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_FLAG", in_ORDER_FLAG) Then GoTo BEFORE_EXIT
   
   
   mServiceName = "E8_RepEMSR828"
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
   out_ORG_FULLCODE = SASDGetValue(gSaSc, rcode, "ORG_FULLCODE")
   out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   out_BUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   out_TIMES_NO = SASDGetValue(gSaSc, rcode, "TIMES_NO")
   out_EQ_TYPE_CODE = SASDGetValue(gSaSc, rcode, "EQ_TYPE_CODE")
   out_EQ_CAP_CODE = SASDGetValue(gSaSc, rcode, "EQ_CAP_CODE")
   out_EQUIP_NAME = SASDGetValue(gSaSc, rcode, "EQUIP_NAME")
   out_CNT = SASDGetValue(gSaSc, rcode, "CNT")
   lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim mReport(1) As TypeMachine
   lng_ORG_FULLCODE = 1
   lng_ORG_NAME = 1
   lng_BUDGET_YEAR = 1
   lng_TIMES_NO = 1
   lng_EQ_TYPE_CODE = 1
   lng_EQ_CAP_CODE = 1
   lng_EQUIP_NAME = 1
   lng_CNT = 1
   
   Call SET_FormatPage
   mORG_FULLCODE = Trim$(GetParam(out_ORG_FULLCODE, 1, blnEOF))
   mOrg_Name = Trim$(GetParam(out_ORG_NAME, 1, blnEOF))
   mBUDGET_YEAR = Trim$(GetParam(out_BUDGET_YEAR, 1, blnEOF))
   mTIMES_NO = Trim$(GetParam(out_TIMES_NO, 1, blnEOF))
   mEQ_TYPE_CODE = Trim$(GetParam(out_EQ_TYPE_CODE, 1, blnEOF))
   mEQ_CAP_CODE = Trim$(GetParam(out_EQ_CAP_CODE, 1, blnEOF))
   mEQUIP_NAME = Trim$(GetParam(out_EQUIP_NAME, 1, blnEOF))
   mCNT = Trim$(GetParam(out_CNT, 1, blnEOF))
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 14 'G_FONTSIZEDETAIL
   mVSP.FontBold = G_FONTBOLDDETAIL
'   ReDim mTotal(CONST_EQ_AUDIT To CONST_EQ_APPROVE_DISP) As Double
'   ReDim mSumTotal(CONST_EQ_AUDIT To CONST_EQ_APPROVE_DISP) As Double
   For i = 1 To lngRowCount
      pData(CONST_NO) = i
      pData(CONST_ORG_FULLCODE) = Trim$(GetParam(out_ORG_FULLCODE, lng_ORG_FULLCODE, blnEOF))
      pData(CONST_ORG_FULLCODE) = IIf(pData(CONST_ORG_FULLCODE) <> "", Format_OrgAddress(pData(CONST_ORG_FULLCODE), True), pData(CONST_ORG_FULLCODE))
      pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(CONST_BUDGET_YEAR) = Trim$(GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF))
      pData(CONST_TIMES_NO) = Format_Number(Trim$(GetParam(out_TIMES_NO, lng_TIMES_NO, blnEOF)), 0, True)
      
      pData(CONST_EQ_TYPE_CODE) = Trim$(GetParam(out_EQ_TYPE_CODE, lng_EQ_TYPE_CODE, blnEOF))
      pData(CONST_EQ_CAP_CODE) = Trim$(GetParam(out_EQ_CAP_CODE, lng_EQ_CAP_CODE, blnEOF))
      pData(CONST_EQUIP_NAME) = Trim$(GetParam(out_EQUIP_NAME, lng_EQUIP_NAME, blnEOF))
      pData(CONST_CNT) = Format_Number(Trim$(GetParam(out_CNT, lng_CNT, blnEOF)), 0, True)
      
      Call GetData(pData)
      Call PrintDetail(i)
'
   Next
'   Call PrintTotal
'   Call PrintSumTotal
'   Call PrintComment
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
   
   '"^5|^10|^30|^10|^45|^10;"
   sDetail = mReport(1).No & "|" & mReport(1).ORG_FULLCODE & "|"
   sDetail = sDetail & mReport(1).Org_Name & "|" & mReport(1).TIMES_NO & "/" & mReport(1).BUDGET_YEAR & "|" & mReport(1).EQUIP_NAME & "|"
   sDetail = sDetail & mReport(1).Cnt & "|" & VSP_NEW_LINE
   
   mORG_FULLCODE = mReport(1).ORG_FULLCODE
   mOrg_Name = mReport(1).Org_Name
   mBUDGET_YEAR = mReport(1).BUDGET_YEAR
   mTIMES_NO = mReport(1).TIMES_NO
   mEQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
   mEQ_CAP_CODE = mReport(1).EQ_CAP_CODE
   mEQUIP_NAME = mReport(1).EQUIP_NAME
   mCNT = mReport(1).Cnt

   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + mLineDiff))
   Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
   
'   mTotal(CONST_EQ_AUDIT) = mTotal(CONST_EQ_AUDIT) + val(mEQ_AUDIT)
'   mTotal(CONST_EQ_ORG_REQ) = mTotal(CONST_EQ_ORG_REQ) + val(mEQ_ORG_REQ)
'   mTotal(CONST_SUM_EQ_AUDIT_AND_ORG_REQ) = mTotal(CONST_SUM_EQ_AUDIT_AND_ORG_REQ) + val(mSUM_EQ_AUDIT_AND_ORG_REQ)
'   mTotal(CONST_EQ_JN1) = mTotal(CONST_EQ_JN1) + val(mEQ_JN1)
'   mTotal(CONST_EQ_JN2_FLAG_DISP_Y) = mTotal(CONST_EQ_JN2_FLAG_DISP_Y) + val(mEQ_JN2_FLAG_DISP_Y)
'   mTotal(CONST_EQ_JN2_FLAG_DISP_N) = mTotal(CONST_EQ_JN2_FLAG_DISP_N) + val(mEQ_JN2_FLAG_DISP_N)
'   mTotal(CONST_EQ_PRESENT) = mTotal(CONST_EQ_PRESENT) + val(mEQ_PRESENT)
'   mTotal(CONST_EQ_PRESENT_OFFICER_AFT_Y) = mTotal(CONST_EQ_PRESENT_OFFICER_AFT_Y) + val(mEQ_PRESENT_OFFICER_AFT_Y)
'   mTotal(CONST_EQ_PRESENT_OFFICER_AFT_N) = mTotal(CONST_EQ_PRESENT_OFFICER_AFT_N) + val(mEQ_PRESENT_OFFICER_AFT_N)
'   mTotal(CONST_EQ_APPROVE_DISP) = mTotal(CONST_EQ_APPROVE_DISP) + val(mEQ_APPROVE_DISP)
'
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
   mReport(0).No = mReport(1).No
   mReport(0).ORG_FULLCODE = mReport(1).ORG_FULLCODE
   mReport(0).Org_Name = mReport(1).Org_Name
   mReport(0).BUDGET_YEAR = mReport(1).BUDGET_YEAR
   mReport(0).TIMES_NO = mReport(1).TIMES_NO
   mReport(0).EQUIP_NAME = mReport(1).EQUIP_NAME
   mReport(0).Cnt = mReport(1).Cnt
   mReport(0).EQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
   mReport(0).EQ_CAP_CODE = mReport(1).EQ_CAP_CODE
  
   mReport(1).No = pData(CONST_NO)
   mReport(1).ORG_FULLCODE = pData(CONST_ORG_FULLCODE)
   mReport(1).Org_Name = pData(CONST_ORG_NAME)
   mReport(1).BUDGET_YEAR = pData(CONST_BUDGET_YEAR)
   mReport(1).TIMES_NO = pData(CONST_TIMES_NO)
   mReport(1).EQUIP_NAME = pData(CONST_EQUIP_NAME)
   mReport(1).Cnt = pData(CONST_CNT)
   mReport(1).EQ_TYPE_CODE = pData(CONST_EQ_TYPE_CODE)
   mReport(1).EQ_CAP_CODE = pData(CONST_EQ_CAP_CODE)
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
Private Sub PrintComment()
   Dim blnFBold As Boolean
   Dim lngFSize As Long
   Dim tblBorder As TableBorderSettings
   Dim sCaption1 As String, sCaption6 As String
   Dim sCaption2 As String, sCaption7 As String
   Dim sCaption3 As String, sCaption8 As String
   Dim sCaption4 As String, sCaption9 As String
   Dim sCaption5 As String, sCaption10 As String
   Dim sHeader As String
   
   sCaption1 = "คำอธิบายขั้นตอนการดำเนินการ"
   sCaption2 = "1. ขอจำหน่ายหรือสั่งให้จำหน่าย (จน.1)"
   sCaption3 = Space(55) & "4. คณะกรรมการอนุกรรมการพิจารณา"
   sCaption4 = "2. เสนอตั้งกรรมการ และดำเนินการสอบหาข้อเท็จจริง จัดทำ (จน.2)"
   sCaption5 = Space(27) & "4.1 เห็นชอบให้จำหน่าย "
   sCaption6 = Space(10) & "2.1 ควรจำหน่าย"
   sCaption7 = Space(78) & "4.2 ระงับการจำหน่าย "
   sCaption8 = Space(10) & "2.2 ควรระงับ"
   sCaption9 = Space(77) & "5. คณะกรรมการบริหารเงินทุนฯอนุมัติจำหน่าย"
   sCaption10 = "3. ส่วนกลางตรวจสอบเอกสารและตรวจภาคสนามที่จำเป็นแล้ว"
   With mVSP
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
'      '##############################
     .currentX = .MarginLeft
     .FontSize = 14 'G_FONTSIZEHEADER  ' 12
     .TableBorder = tbNone
     .FontBold = True
     .FontUnderline = True
     .TextAlign = taLeftBottom
     .Text = vbCrLf & sCaption1 & vbCrLf
     '=================  New Line ==================
     .FontSize = G_FONTSIZEHEADER  ' 12
     .FontBold = False
     .FontUnderline = False
     .TextAlign = taLeftBottom
     .Text = sCaption2
     .FontSize = G_FONTSIZEHEADER  '14
     .FontBold = False
     .Text = sCaption3 & vbCrLf
     '=================  New Line ==================
     .FontSize = G_FONTSIZEHEADER  ' 14
     .FontBold = False
     .FontUnderline = False
     .TextAlign = taLeftBottom
     .Text = sCaption4
     .FontSize = G_FONTSIZEHEADER  '14
     .FontBold = False
     .Text = sCaption5 & vbCrLf
     '=================  New Line ==================
     .FontSize = G_FONTSIZEHEADER  ' 14
     .FontBold = False
     .FontUnderline = False
     .TextAlign = taLeftBottom
     .Text = sCaption6
     .FontSize = G_FONTSIZEHEADER  '14
     .FontBold = False
     .Text = sCaption7 & vbCrLf
     '=================  New Line ==================
     .FontSize = G_FONTSIZEHEADER  ' 14
     .FontBold = False
     .FontUnderline = False
     .TextAlign = taLeftBottom
     .Text = sCaption8
     .FontSize = G_FONTSIZEHEADER  '14
     .FontBold = False
     .Text = sCaption9 & vbCrLf
     '=================  New Line ==================
     .FontSize = G_FONTSIZEHEADER  ' 14
     .FontBold = False
     .FontUnderline = False
     .TextAlign = taLeftBottom
     .Text = sCaption10 & vbCrLf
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
'
'   Format_Number (Trim$(GetParam(out_EQ_APPROVE_DISP, 1, blnEOF)))
 
'   sDetail = "|รวมทั้งหมด|" & Format_Number(mSumTotal(CONST_EQ_AUDIT), 0, True) & "|" & Format_Number(mSumTotal(CONST_EQ_ORG_REQ), 0, True) & "|" & Format_Number(mSumTotal(CONST_SUM_EQ_AUDIT_AND_ORG_REQ), 0, True) & "|" & Format_Number(mSumTotal(CONST_EQ_JN1), 0, True) & "|" & Format_Number(mSumTotal(CONST_EQ_JN2_FLAG_DISP_Y), 0, True) & "|" & Format_Number(mSumTotal(CONST_EQ_JN2_FLAG_DISP_N), 0, True) & "|" & Format_Number(mSumTotal(CONST_EQ_PRESENT), 0, True) & "|" & Format_Number(mSumTotal(CONST_EQ_PRESENT_OFFICER_AFT_Y), 0, True) & "|" & Format_Number(mSumTotal(CONST_EQ_PRESENT_OFFICER_AFT_N), 0, True) & "|" & Format_Number(mSumTotal(CONST_EQ_APPROVE_DISP), 0, True) & "||;"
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
'   lngFSize = mVSP.FontSize
'   blnFBold = mVSP.FontBold
'   tblBorder = mVSP.TableBorder
'   mVSP.FontName = G_FONTNAMEDETAIL
'   mVSP.FontSize = 14 'G_FONTSIZEDETAIL
'   mVSP.FontBold = G_FONTBOLDDETAIL
'   'Sum of Total

'   For i = CONST_EQ_AUDIT To CONST_EQ_APPROVE_DISP
'      mSumTotal(i) = mSumTotal(i) + mTotal(i)
'   Next i
'   mVSP.currentX = mVSP.MarginLeft
'   sDetail = "|" & Space(10) & "รวม" & " |" & mTotal(CONST_EQ_AUDIT) & "|" & mTotal(CONST_EQ_ORG_REQ) & "|" & mTotal(CONST_SUM_EQ_AUDIT_AND_ORG_REQ) & "|" & mTotal(CONST_EQ_JN1) & "|" & mTotal(CONST_EQ_JN2_FLAG_DISP_Y) & "|" & mTotal(CONST_EQ_JN2_FLAG_DISP_N) & "|" & mTotal(CONST_EQ_PRESENT) & "|" & mTotal(CONST_EQ_PRESENT_OFFICER_AFT_Y) & "|" & mTotal(CONST_EQ_PRESENT_OFFICER_AFT_N) & "|" & mTotal(CONST_EQ_APPROVE_DISP) & "||;"
'   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + 4000) + mLineDiff)
'   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, 2, 12)
'   Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, sHeader, sDetail, mCol)
'   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'   mVSP.FontSize = lngFSize
'   mVSP.FontBold = blnFBold
'   mVSP.TableBorder = tblBorder
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub


