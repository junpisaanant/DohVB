VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR826"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR826"
Private Const SCREEN_ID As String = "EMSR826"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private mLineDiff As Double
Private iNo As Long
Private mOverleyY As Double
Private Type TypeMachine
No As String
ORG_FULLCODE As String
Org_Name As String
EQ_TYPE_CODE As String
EQ_TYPE_NAME As String
EQ_CAP_NAME As String
DOH_NO As String
EQUIP_MAKE_AND_MODEL_NAME As String
ECO_LIFE_DOH As String
REAL_LIFE As String
COST As String
DOH_CNT As String
SUM_COST As String
End Type
Private in_FLAG_YEARLY As String
Private mReport() As TypeMachine

Private Const CONST_FORMAT_HEADER_REPORT = "<60|^20|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION = "<100" & VSP_NEW_LINE

Private Const CONST_FORMAT_HEADER3_TABLE_Y = "^4|^7|^20|^5|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER3_TABLE_N = "^4|^7|^20|^20|^8|^20|^6|^5|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE_Y = "^4|^7|<20|^5|>10" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE_N = "^4|^7|<20|<20|^8|<20|^6|^5|>10" & VSP_NEW_LINE
Private Const CONST_FORMAT_SUMMARY_TABLE_Y = "^4|^7|<20|^5|>10" & VSP_NEW_LINE
Private Const CONST_FORMAT_SUMMARY_TABLE_N = "^4|^7|<20|<20|^8|<20|^6|^5|>10" & VSP_NEW_LINE
Private Const CONST_FORMAT_COMMENT = "<50|^50" & VSP_NEW_LINE

Private Const CONST_COL_COUNT_N = 11
Private Const CONST_COL_COUNT_Y = 5
Private Const CONST_ORG_FULLCODE = 0
Private Const CONST_ORG_NAME = 1

Private Const CONST_DOH_CNT = 2
Private Const CONST_SUM_COST = 3
Private Const CONST_EQ_TYPE_CODE = 2
Private Const CONST_EQ_TYPE_NAME = 3
Private Const CONST_NO_Y = 4

Private Const CONST_EQ_CAP_NAME = 4
Private Const CONST_DOH_NO = 5
Private Const CONST_EQUIP_MAKE_AND_MODEL_NAME = 6
Private Const CONST_ECO_LIFE_DOH = 7
Private Const CONST_REAL_LIFE = 8
Private Const CONST_COST = 9
Private Const CONST_NO_N = 10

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

Private mORG_CODE_SCODE As String
Private mORG_FULLCODE As String
Private mOrg_Name As String
Private mEQ_TYPE_CODE As String
Private mEQUIP_NAME As String
Private mDOH_NO As String
Private mEQUIP_MAKE_AND_MODEL_NAME As String
Private mECO_LIFE_DOH As String
Private mREAL_LIFE As String
Private mCOST As String
Private mDOH_CNT As String
Private mSUM_COST As String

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
   in_FLAG_YEARLY = Trim$(mPara("FLAG_YEARLY"))
   If in_FLAG_YEARLY = "Y" Then
      Call mCArray.init(CONST_COL_COUNT_Y)
   Else
      Call mCArray.init(CONST_COL_COUNT_N)
   End If
End Property

Private Property Let FLAG_YEARLY(val As String)
   in_FLAG_YEARLY = val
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
If in_FLAG_YEARLY = "Y" Then
   sCaption1 = "รายงานเครื่องจักรกลที่เห็นควรจำหน่ายในการตรวจสอบครุภัณฑ์ประจำปี ที่ยังไม่ทำบัญชีเครื่องจักรกลที่ควรจำหน่าย (จน.1)"
Else
   sCaption1 = "รายงานเครื่องจักรกลที่เห็นควรจำหน่ายในการตรวจสอบครุภัณฑ์ระหว่างปี ที่ยังไม่ทำบัญชีเครื่องจักรกลที่ควรจำหน่าย (จน.1)"
End If

sCaption2 = "หน้าที่ " & mVSP.CurrentPage
sCaption3 = "ปีงบประมาณ " & mPara("BUDGET_YEAR")
sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
With mVSP
'*******************************เก็บค่า*********************
     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder

'***********************************************************
      mOverleyY = .currentY
      Call PrintHeaderGlobal(mVSP, sCaption1, sCaption3, GetServerUserDate(True), , , , "<28|^44|>28" & VSP_NEW_LINE)
      

'      If in_ORG_CODE_FROM <> "" Then
'         in_ORG_CODE_FROM = Replace(Trim$(mPara("ORG_CODE_SCODE_FROM")), "-", "")
'         in_ORG_CODE_FROM = Replace(in_ORG_CODE_FROM, "-", "")
'      End If
'      in_ORG_CODE_TO = Trim$(mPara("ORG_CODE_SCODE_TO"))
'      If in_ORG_CODE_TO <> "" Then
'         in_ORG_CODE_TO = Replace(Trim$(mPara("ORG_CODE_SCODE_TO")), "-", "")
'         in_ORG_CODE_TO = Replace(in_ORG_CODE_TO, "-", "")
'      End If
'
'      in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
'      in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
      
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
         sCondition = sCondition & " รหัสประเภทเครื่องจักรกล จาก " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & ":" & Trim$(mPara("EQ_NAME_FROM"))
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
      curY = .currentY - 575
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
'     .Text = ""
'     .FontSize = G_FONTSIZEHEADER  '12
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = ""
'     '=================  New Line ==================
'     .FontSize = G_FONTSIZETOP  ' 16
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = ""
'     .FontSize = G_FONTSIZEHEADER  '12
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = ""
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
   .FontBold = G_FONTBOLDHEADER
   .TableBorder = tbAll
   '########################  Line 1 ##################################
   If in_FLAG_YEARLY = "Y" Then
         Call .StartTable
         sCaption = "ลำดับ|"
         sCaption = sCaption & "รหัสศูนย์เครื่องจักรกล|"
         sCaption = sCaption & "ศูนย์เครื่องจักรกล|"
         sCaption = sCaption & "จำนวน|"
         sCaption = sCaption & "ราคาซื้อหรือได้มา(บาท)" & VSP_NEW_LINE
         Call .AddTable(CONST_FORMAT_HEADER3_TABLE_Y, "", sCaption, mCol)
      Call .EndTable
   Else
      Call .StartTable
         sCaption = "ลำดับ|"
         sCaption = sCaption & "รหัสศูนย์" & vbCrLf & "เครื่องจักรกล|"
         sCaption = sCaption & "ศูนย์เครื่องจักรกล|"
         sCaption = sCaption & "ชื่อประเภทเครื่องจักรกล|"
         sCaption = sCaption & "หมายเลข" & vbCrLf & "เครื่องจักรกล|"
         sCaption = sCaption & " ยี่ห้อ-รุ่น " & vbCrLf & "(MODEL)|"
         sCaption = sCaption & "อายุใช้งาน" & vbCrLf & "มาตราฐาน" & vbCrLf & "(ปี)|"
         sCaption = sCaption & "ใช้งาน" & vbCrLf & "มาแล้ว" & vbCrLf & "(ปี)|"
         sCaption = sCaption & "ราคาซื้อ" & vbCrLf & "หรือได้มา" & vbCrLf & "(บาท)" & VSP_NEW_LINE
         Call .AddTable(CONST_FORMAT_HEADER3_TABLE_N, "", sCaption, mCol)
      Call .EndTable
   End If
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
Dim out_EQ_TYPE_CODE As String
Dim out_EQ_TYPE_NAME As String
Dim out_EQ_CAP_NAME As String
Dim out_DOH_NO As String
Dim out_EQUIP_MAKE_MODEL_NAME As String
Dim out_ECO_LIFE_DOH As String
Dim out_REAL_LIFE As String
Dim out_COST As String
Dim out_DOH_CNT As String
Dim out_SUM_COST As String

Dim lng_ORG_FULLCODE As Long
Dim lng_ORG_NAME As Long
Dim lng_EQ_TYPE_CODE As Long
Dim lng_EQ_TYPE_NAME As Long
Dim lng_EQ_CAP_NAME As Long
Dim lng_DOH_NO As Long
Dim lng_EQUIP_MAKE_MODEL_NAME As Long
Dim lng_ECO_LIFE_DOH As Long
Dim lng_REAL_LIFE As Long
Dim lng_COST As Long
Dim lng_DOH_CNT As Long
Dim lng_SUM_COST As Long
Dim mServiceName As String

Dim in_BUDGET_EQUIP_TYPE As String
Dim in_BUDGET_YEAR As String
Dim in_ORG_CODE_FROM As String
Dim in_ORG_CODE_TO As String
Dim in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String

Dim blnEOF As Boolean
preview_report = False

   in_FLAG_YEARLY = Trim$(mPara("FLAG_YEARLY"))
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

   If Not GetDefineAge Then GoTo BEFORE_EXIT
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FLAG_YEARLY", in_FLAG_YEARLY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", in_ORG_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", in_ORG_CODE_TO) Then GoTo BEFORE_EXIT
   mServiceName = "E8_RepEMSR826"
   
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
   
 If in_FLAG_YEARLY = "Y" Then
   out_ORG_FULLCODE = SASDGetValue(gSaSc, rcode, "ORG_FULLCODE")
   out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   out_DOH_CNT = SASDGetValue(gSaSc, rcode, "DOH_CNT")
   out_SUM_COST = SASDGetValue(gSaSc, rcode, "SUM_COST")
 Else
   out_ORG_FULLCODE = SASDGetValue(gSaSc, rcode, "ORG_FULLCODE")
   out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   out_EQ_TYPE_CODE = SASDGetValue(gSaSc, rcode, "EQ_TYPE_CODE")
   out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
   out_EQ_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_EQUIP_MAKE_MODEL_NAME = SASDGetValue(gSaSc, rcode, "EQUIP_MAKE_MODEL_NAME")
   out_ECO_LIFE_DOH = SASDGetValue(gSaSc, rcode, "ECO_LIFE_DOH")
   out_REAL_LIFE = SASDGetValue(gSaSc, rcode, "REAL_LIFE")
   out_COST = SASDGetValue(gSaSc, rcode, "COST")
 End If
 
   lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   ReDim mReport(1) As TypeMachine
   lng_ORG_FULLCODE = 1
   lng_ORG_NAME = 1
   lng_EQ_TYPE_CODE = 1
   lng_EQ_TYPE_NAME = 1
   lng_EQ_CAP_NAME = 1
   lng_DOH_NO = 1
   lng_EQUIP_MAKE_MODEL_NAME = 1
   lng_ECO_LIFE_DOH = 1
   lng_REAL_LIFE = 1
   lng_COST = 1
   lng_DOH_CNT = 1
   lng_SUM_COST = 1

   Call SET_FormatPage
   
   If in_FLAG_YEARLY = "Y" Then
      ReDim pData(CONST_COL_COUNT_Y - 1) As String
      mORG_FULLCODE = Trim$(GetParam(out_ORG_FULLCODE, 1, blnEOF))
      mOrg_Name = Trim$(GetParam(out_ORG_NAME, 1, blnEOF))
      mDOH_CNT = Format_Number(Trim$(GetParam(out_DOH_CNT, 1, blnEOF)), 0, True)
      mSUM_COST = Format_Number(Trim$(GetParam(out_SUM_COST, 1, blnEOF)), 2, True)
   Else
      ReDim pData(CONST_COL_COUNT_N - 1) As String
      mORG_FULLCODE = Trim$(GetParam(out_ORG_FULLCODE, 1, blnEOF))
      mOrg_Name = Trim$(GetParam(out_ORG_NAME, 1, blnEOF))
      mEQ_TYPE_CODE = Trim$(GetParam(out_EQ_TYPE_CODE, 1, blnEOF))
      mEQUIP_NAME = Trim$(GetParam(out_EQ_TYPE_NAME, 1, blnEOF)) & " " & Trim$(GetParam(out_EQ_CAP_NAME, 1, blnEOF))
      mDOH_NO = Trim$(GetParam(out_DOH_NO, 1, blnEOF))
      mEQUIP_MAKE_AND_MODEL_NAME = Trim$(GetParam(out_EQUIP_MAKE_MODEL_NAME, 1, blnEOF))
      mECO_LIFE_DOH = Format_Number(Trim$(GetParam(out_ECO_LIFE_DOH, 1, blnEOF)))
      mREAL_LIFE = Format_Number(Trim$(GetParam(out_REAL_LIFE, 1, blnEOF)))
      mCOST = Format_Number(Trim$(GetParam(out_COST, 1, blnEOF)))
   End If
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 14 'G_FONTSIZEDETAIL
   mVSP.FontBold = G_FONTBOLDDETAIL
   For i = 1 To lngRowCount
      
      If in_FLAG_YEARLY = "Y" Then
         pData(CONST_NO_Y) = i
         pData(CONST_ORG_FULLCODE) = Format_OrgAddress(Trim$(GetParam(out_ORG_FULLCODE, lng_ORG_FULLCODE, blnEOF)))
         pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
         pData(CONST_DOH_CNT) = Format_Number(Trim$(GetParam(out_DOH_CNT, lng_DOH_CNT, blnEOF)), 0, True)
         pData(CONST_SUM_COST) = Format_Number(Trim$(GetParam(out_SUM_COST, lng_SUM_COST, blnEOF)), 2, True)
      Else
         pData(CONST_NO_N) = i
         pData(CONST_ORG_FULLCODE) = Format_OrgAddress(Trim$(GetParam(out_ORG_FULLCODE, lng_ORG_FULLCODE, blnEOF)))
         pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
         pData(CONST_EQ_TYPE_CODE) = Trim$(GetParam(out_EQ_TYPE_CODE, lng_EQ_TYPE_CODE, blnEOF))
         pData(CONST_EQ_TYPE_NAME) = Trim$(GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF))
         pData(CONST_EQ_CAP_NAME) = Trim$(GetParam(out_EQ_CAP_NAME, lng_EQ_CAP_NAME, blnEOF))
         pData(CONST_DOH_NO) = Format_Machine(Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF)))
         pData(CONST_EQUIP_MAKE_AND_MODEL_NAME) = Trim$(GetParam(out_EQUIP_MAKE_MODEL_NAME, lng_EQUIP_MAKE_MODEL_NAME, blnEOF))
         pData(CONST_ECO_LIFE_DOH) = Format_Number(Trim$(GetParam(out_ECO_LIFE_DOH, lng_ECO_LIFE_DOH, blnEOF)), 0, True)
         pData(CONST_REAL_LIFE) = Format_Number(Trim$(GetParam(out_REAL_LIFE, lng_REAL_LIFE, blnEOF)), 0, True)
         pData(CONST_COST) = Format_Number(Trim$(GetParam(out_COST, lng_COST, blnEOF)), 2, True)
      End If
      Call GetData(pData)
      Call PrintDetail(i)
   Next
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
   
   If in_FLAG_YEARLY = "Y" Then
      sDetail = mReport(1).No & "|" & mReport(1).ORG_FULLCODE & "|"
      sDetail = sDetail & mReport(1).Org_Name & "|"
      sDetail = sDetail & mReport(1).DOH_CNT & "|"
      sDetail = sDetail & mReport(1).SUM_COST & "|" & VSP_NEW_LINE
      mORG_FULLCODE = mReport(0).ORG_FULLCODE
      mOrg_Name = mReport(1).Org_Name
      mDOH_CNT = mReport(1).DOH_CNT
      mSUM_COST = mReport(1).SUM_COST
      
      Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE_Y, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + mLineDiff))
      Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE_Y, "", sDetail, mCol)
   Else
      sDetail = mReport(1).No & "|" & mReport(1).ORG_FULLCODE & "|"
      sDetail = sDetail & mReport(1).Org_Name & "|"
      sDetail = sDetail & mReport(1).EQ_TYPE_NAME & vbCrLf & mReport(1).EQ_CAP_NAME & "|"
      sDetail = sDetail & mReport(1).DOH_NO & "|"
      sDetail = sDetail & mReport(1).EQUIP_MAKE_AND_MODEL_NAME & "|"
      sDetail = sDetail & mReport(1).ECO_LIFE_DOH & "|"
      sDetail = sDetail & mReport(1).REAL_LIFE & "|"
      sDetail = sDetail & mReport(1).COST & "|"
      sDetail = sDetail & mReport(1).COST & "|" & VSP_NEW_LINE
      mORG_FULLCODE = mReport(0).ORG_FULLCODE
      mOrg_Name = mReport(1).Org_Name
      mEQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
      mEQUIP_NAME = mReport(1).EQ_TYPE_NAME & vbCrLf & mReport(1).EQ_CAP_NAME
      mDOH_NO = mReport(1).DOH_NO
      mEQUIP_MAKE_AND_MODEL_NAME = mReport(1).EQUIP_MAKE_AND_MODEL_NAME
      mECO_LIFE_DOH = mReport(1).ECO_LIFE_DOH
      mREAL_LIFE = mReport(1).REAL_LIFE
      mCOST = mReport(1).COST
      Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE_N, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + mLineDiff))
      Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE_N, "", sDetail, mCol)
   End If
   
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
If in_FLAG_YEARLY = "Y" Then
   mReport(0).No = mReport(1).No
   mReport(0).ORG_FULLCODE = mReport(1).ORG_FULLCODE
   mReport(0).Org_Name = mReport(1).Org_Name
   mReport(0).DOH_CNT = mReport(1).DOH_CNT
   mReport(0).SUM_COST = mReport(1).SUM_COST
   
   mReport(1).No = pData(CONST_NO_Y)
   mReport(1).ORG_FULLCODE = pData(CONST_ORG_FULLCODE)
   mReport(1).Org_Name = pData(CONST_ORG_NAME)
   mReport(1).DOH_CNT = pData(CONST_DOH_CNT)
   mReport(1).SUM_COST = pData(CONST_SUM_COST)
Else
   mReport(0).No = mReport(1).No
   mReport(0).ORG_FULLCODE = mReport(1).ORG_FULLCODE
   mReport(0).Org_Name = mReport(1).Org_Name
   mReport(0).EQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
   mReport(0).EQ_TYPE_NAME = mReport(1).EQ_TYPE_NAME
   mReport(0).EQ_CAP_NAME = mReport(1).EQ_CAP_NAME
   mReport(0).DOH_NO = mReport(1).DOH_NO
   mReport(0).EQUIP_MAKE_AND_MODEL_NAME = mReport(1).EQUIP_MAKE_AND_MODEL_NAME
   mReport(0).ECO_LIFE_DOH = mReport(1).ECO_LIFE_DOH
   mReport(0).REAL_LIFE = mReport(1).REAL_LIFE
   mReport(0).COST = mReport(1).COST

   mReport(1).No = pData(CONST_NO_N)
   mReport(1).ORG_FULLCODE = pData(CONST_ORG_FULLCODE)
   mReport(1).Org_Name = pData(CONST_ORG_NAME)
   mReport(1).EQ_TYPE_CODE = pData(CONST_EQ_TYPE_CODE)
   mReport(1).EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
   mReport(1).EQ_CAP_NAME = pData(CONST_EQ_CAP_NAME)
   mReport(1).DOH_NO = pData(CONST_DOH_NO)
   mReport(1).EQUIP_MAKE_AND_MODEL_NAME = pData(CONST_EQUIP_MAKE_AND_MODEL_NAME)
   mReport(1).ECO_LIFE_DOH = pData(CONST_ECO_LIFE_DOH)
   mReport(1).REAL_LIFE = pData(CONST_REAL_LIFE)
   mReport(1).COST = pData(CONST_COST)
End If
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
