VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR825"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR825"
Private Const SCREEN_ID As String = "EMSR825"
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
Dim mOverleyY As Long
Private Type TypeMachine
No As String
ORG_FULLCODE As String
Org_Name As String
DOH_NO As String
EQ_TYPE_CODE As String
EQ_TYPE_CAP_NAME As String
EQ_MAKE_MODEL_NAME As String
PURCHASE_AMOUNT As String
VALUE_CURRENT As String
SUM_AMOUNT As String
EQ_IND_ID As String
DEFINE_WORK_YEAR As String
REAL_LIFE As String
UTIL_RETRO_3_YEAR As String
UTIL_RETRO_2_YEAR As String
UTIL_RETRO_1_YEAR As String
COST_RETRO_3_YEAR As String
COST_RETRO_2_YEAR As String
COST_RETRO_1_YEAR As String
H_WORK_RETRO_3_YEAR As String
H_WORK_RETRO_2_YEAR As String
H_WORK_RETRO_1_YEAR As String
STD_TIME As String
CAN_OPERATE As String
ESTIMATE_VALUE As String
PER_VALUE As String
EXCEED As String
RESULT_APPROVE As String
REASON_APPROVE As String
CHANGE_VALUE_TO As String
OFFICER_OPINION As String
End Type

Private mReport() As TypeMachine

Private Const CONST_FORMAT_HEADER_REPORT = "<60|^20|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADERCON_REPORT = "<80|^10|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE

Private Const CONST_FORMAT_HEADER3_TABLE = "^4|^10|^9|^10|^9|^8|^9|^8|^5|^5|^5|^5|^5|^5|^7|^7|^7|^5|^5|^5|^5|^5|^6|^8|^8|^8|^9|^9|^6|^5" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = "^4|<10|^9|<10|<9|>8|>9|>8|>5|>5|>5|>5|>5|>5|>7|>7|>7|>5|>5|>5|>5|^5|^6|>8|>8|>8|<9|<9|>6|^5" & VSP_NEW_LINE
'Private Const CONST_FORMAT_SUMMARY_TABLE = "^4|^10|^16|^10|^10|^11|^10|^5|^5|^5|^5|^5|^5|^5|^5|^5|^5|^5|^5|^6|^5|^7|^8|^8|^7|^8|^10|^6|^5;"
Private Const CONST_FORMAT_COMMENT = "<50|^50" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION = "<100" & VSP_NEW_LINE
Private Const CONST_COL_COUNT = 31
Private Const CONST_ORG_FULLCODE = 0
Private Const CONST_ORG_NAME = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_EQ_TYPE_CODE = 3
Private Const CONST_EQ_TYPE_CAP_NAME = 4
Private Const CONST_EQ_MAKE_MODEL_NAME = 5
Private Const CONST_PURCHASE_AMOUNT = 6
Private Const CONST_VALUE_CURRENT = 7
Private Const CONST_SUM_AMOUNT = 8
Private Const CONST_EQ_IND_ID = 9
Private Const CONST_DEFINE_WORK_YEAR = 10
Private Const CONST_REAL_LIFE = 11
Private Const CONST_UTIL_RETRO_3_YEAR = 12
Private Const CONST_UTIL_RETRO_2_YEAR = 13
Private Const CONST_UTIL_RETRO_1_YEAR = 14
Private Const CONST_COST_RETRO_3_YEAR = 15
Private Const CONST_COST_RETRO_2_YEAR = 16
Private Const CONST_COST_RETRO_1_YEAR = 17
Private Const CONST_H_WORK_RETRO_3_YEAR = 18
Private Const CONST_H_WORK_RETRO_2_YEAR = 19
Private Const CONST_H_WORK_RETRO_1_YEAR = 20
Private Const CONST_STD_TIME = 21
Private Const CONST_CAN_OPERATE = 22
Private Const CONST_ESTIMATE_VALUE = 23
Private Const CONST_PER_VALUE = 24
Private Const CONST_EXCEED = 25
Private Const CONST_RESULT_APPROVE = 26
Private Const CONST_REASON_APPROVE = 27
Private Const CONST_CHANGE_VALUE_TO = 28
Private Const CONST_OFFICER_OPINION = 29
Private Const CONST_NO = 30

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
Private mDOH_NO As String
Private mEQ_TYPE_CODE As String
Private mEQ_TYPE_CAP_NAME As String
Private mEQ_MAKE_MODEL_NAME As String
Private mPURCHASE_AMOUNT As String
Private mVALUE_CURRENT As String
Private mSUM_AMOUNT As String
Private mEQ_IND_ID As String
Private mDEFINE_WORK_YEAR As String
Private mREAL_LIFE As String
Private mUTIL_RETRO_3_YEAR As String
Private mUTIL_RETRO_2_YEAR As String
Private mUTIL_RETRO_1_YEAR As String
Private mCOST_RETRO_3_YEAR As String
Private mCOST_RETRO_2_YEAR As String
Private mCOST_RETRO_1_YEAR As String
Private mH_WORK_RETRO_3_YEAR As String
Private mH_WORK_RETRO_2_YEAR As String
Private mH_WORK_RETRO_1_YEAR As String
Private mSTD_TIME As String
Private mCAN_OPERATE As String
Private mESTIMATE_VALUE As String
Private mPER_VALUE As String
Private mEXCEED As String
Private mRESULT_APPROVE As String
Private mREASON_APPROVE As String
Private mCHANGE_VALUE_TO As String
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
   .PaperSize = pprA3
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
Dim sCondtion As String
Dim sHeader As String
Dim StartCurX As Long
Dim StartCurY As Long
Dim CurX As Long
Dim curY As Long
StartCurX = 752
StartCurY = 720

If mPara("FLAG_BEF_AFT") = "1" Then  'ก่อน
   sCaption1 = "เครื่องจักรกลที่ควรจำหน่ายก่อนเสนอคณะอนุกรรมการพิจารณาการจำหน่ายฯ" & vbCrLf & "พิจารณาเห็นชอบ/ไม่เห็นชอบ ให้จำหน่าย"
ElseIf mPara("FLAG_BEF_AFT") = "2" Then
   sCaption1 = "เครื่องจักรกลที่ควรจำหน่ายผ่านการพิจารณาจากคณะอนุกรรมการ" & vbCrLf & "พิจารณาเห็นชอบ/ไม่เห็นชอบ ให้จำหน่าย"
End If

sCaption2 = "หน้าที่ " & mVSP.CurrentPage

If mPara("TIMES_NO") <> "" Then
   sCaption3 = "ครั้งที่ " & mPara("TIMES_NO") & "/ปีงบประมาณ" & mPara("BUDGET_YEAR")
Else
   sCaption3 = "ปีงบประมาณ" & mPara("BUDGET_YEAR")
End If
sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
With mVSP
'*******************************เก็บค่า*********************
     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder
     
'      mOverleyY = .currentY
      Call PrintHeaderGlobal(mVSP, sCaption1, sCaption3, GetServerUserDate(True), , , , "<28|^44|>28" & VSP_NEW_LINE)


'   in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
'   in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))

'   in_ORDER_FLAG = Trim$(mPara("ORDER_FLAG"))
   
     .FontSize = 14
     .FontBold = False
     sCondtion = ""
     sCondtion = "เงื่อนไข : "

   If Trim$(mPara("ORG_CODE_FROM")) <> "" Then
         sCondtion = sCondtion & "ศูนย์เครื่องจักรกล จาก " & Trim$(mPara("ORG_CODE_FROM")) & " : " & Trim$(mPara("ORG_NAME_FROM"))
      If Trim$(mPara("ORG_CODE_TO")) <> "" Then
         sCondtion = sCondtion & " ถึง " & Trim$(mPara("ORG_CODE_TO")) & " : " & Trim$(mPara("ORG_NAME_TO"))
      End If
   End If
   
   If Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "" Then
         sCondtion = sCondtion & "รหัสประเภทเครื่องจักรกล จาก " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & " : " & Trim$(mPara("EQ_TYPE_NAME_FROM"))
      If Trim$(mPara("EQ_TYPE_CODE_TO")) <> "" Then
         sCondtion = sCondtion & " ถึง " & Trim$(mPara("EQ_TYPE_CODE_TO")) & " : " & Trim$(mPara("EQ_TYPE_NAME_TO"))
      End If
   End If


.StartTable
     sCondtion = sCondtion & "|" & VSP_NEW_LINE
      .TableBorder = tbNone
     Call .AddTable(CONST_FORMAT_CONDITION, sHeader, sCondtion, mCol)
.EndTable

'.StartTable
'   sCondtion = "แบ่งตาม : " & Trim$(mPara("ORDER_CAPTION"))
'   sCondtion = sCondtion & "|;"
'   Call .AddTable(CONST_FORMAT_CONDITION, sHeader, sCondtion, mCol)
'.EndTable

     CurX = .currentX
     curY = .currentY - 590
     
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
'     .Text = sCaption4
'      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "||;", mCol)
''***************************คืนค่า*****************************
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
Dim lYear As Long

sYear = mPara("BUDGET_YEAR")
If Len(sYear) = 4 Then
   sYear = Mid(sYear, 3, 2)
   lYear = val(sYear)
End If

With mVSP
   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   .Text = vbNewLine & vbNewLine
   lngstartY = 2000
   lngLineSpacing = .LineSpacing
   .FontName = G_FONTNAMEHEADER
   .FontSize = G_FONTSIZEPAGEDATE_S
   .FontBold = G_FONTBOLDHEADER
   .TableBorder = tbAll
   '########################  Line 1 ##################################
   Call .StartTable
      sCaption = "ลำ" & vbCrLf & "ดับ" & vbCrLf & "ที่|"
      sCaption = sCaption & "ศูนย์" & vbCrLf & "เครื่องจักรกล|"
      sCaption = sCaption & "หมายเลข" & vbCrLf & "เครื่องจักรกล|"
      sCaption = sCaption & "ประเภท/" & vbCrLf & "สมรรถนะ|"
      sCaption = sCaption & " ยี่ห้อ-รุ่น " & vbCrLf & "(MODEL)|"
      sCaption = sCaption & "ราคาซื้อ" & vbCrLf & "หรือได้มา" & vbCrLf & "(บาท)|"
      sCaption = sCaption & "ราคา" & vbCrLf & "ปัจจุบัน" & vbCrLf & "ตามดัชนี" & vbCrLf & "ผู้บริโภค|"
      sCaption = sCaption & "ประเมิน" & vbCrLf & "ค่าซ่อม" & vbCrLf & "(บาท)|"
      sCaption = sCaption & "ดัชนี" & vbCrLf & "สภาพ" & vbCrLf & "ตาม" & vbCrLf & "จน.|"
      sCaption = sCaption & "อายุ" & vbCrLf & "มาตร" & vbCrLf & "ฐาน" & vbCrLf & "(ปี)|"
      sCaption = sCaption & "ใช้" & vbCrLf & "งาน" & vbCrLf & "มา" & vbCrLf & "แล้ว" & vbCrLf & "(ปี)|"
      sCaption = sCaption & "|||"
      sCaption = sCaption & "|||"
      sCaption = sCaption & "|||"
      sCaption = sCaption & "||"
      sCaption = sCaption & "สามารถ" & vbCrLf & "ปฏิบัติ" & vbCrLf & "งานได้/" & vbCrLf & "ไม่ได้|"
      sCaption = sCaption & "ประเมิน" & vbCrLf & "มุลค่า" & vbCrLf & "ตามสภาพ" & vbCrLf & "เป็นจริง" & vbCrLf & "(บาท)|"
      sCaption = sCaption & "ประเมิน" & vbCrLf & "มุลค่า" & vbCrLf & "เป็น%ของ" & vbCrLf & "ราคา" & vbCrLf & "ปัจจุบัน" & vbCrLf & "ตามดัชนี" & vbCrLf & "ผู้บริโภค|"
      sCaption = sCaption & "อายุใช้งาน" & vbCrLf & "ต่อ" & vbCrLf & "อายุมาตร" & vbCrLf & "ฐาน|"
      sCaption = sCaption & "ผลการ" & vbCrLf & "พิจารณา" & vbCrLf & "ของ" & vbCrLf & "คณะ" & vbCrLf & "กรรมการ|"
      sCaption = sCaption & "ความเห็น" & vbCrLf & "วบก.|"
      sCaption = sCaption & "ปรับ" & vbCrLf & "ราคา" & vbCrLf & "เป็น|"
      sCaption = sCaption & "หมาย" & vbCrLf & "เหตุ|"
      Call .AddTable(CONST_FORMAT_HEADER3_TABLE, "", sCaption, mCol, , , , , False)
      
      sCaption = "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & lYear - 3 & "|" & lYear - 2 & "|" & lYear - 1 & "|"
      sCaption = sCaption & lYear - 3 & "|" & lYear - 2 & "|" & lYear - 1 & "|"
      sCaption = sCaption & lYear - 3 & "|" & lYear - 2 & "|" & lYear - 1 & "|"
      sCaption = sCaption & "มาตร" & vbCrLf & "ฐาน|ชม." & vbCrLf & "วัน" & vbCrLf & "เดือน|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      sCaption = sCaption & "|"
      Call .AddTable(CONST_FORMAT_HEADER3_TABLE, "", sCaption, mCol, , , , , False)

      Call .TableCell(3, tcColSpan, 1, 12)
      Call .TableCell(3, tcColSpan, 1, 15)
      Call .TableCell(3, tcColSpan, 1, 18)
      Call .TableCell(2, tcColSpan, 1, 21)
      
      Call .TableCell(2, tcRowSpan, 1, 1)
      Call .TableCell(2, tcRowSpan, 1, 2)
      Call .TableCell(2, tcRowSpan, 1, 3)
      Call .TableCell(2, tcRowSpan, 1, 4)
      Call .TableCell(2, tcRowSpan, 1, 5)
      Call .TableCell(2, tcRowSpan, 1, 6)
      Call .TableCell(2, tcRowSpan, 1, 7)
      Call .TableCell(2, tcRowSpan, 1, 8)
      Call .TableCell(2, tcRowSpan, 1, 9)
      Call .TableCell(2, tcRowSpan, 1, 10)
      Call .TableCell(2, tcRowSpan, 1, 11)
      
      Call .TableCell(2, tcRowSpan, 1, 23)
      Call .TableCell(2, tcRowSpan, 1, 24)
      Call .TableCell(2, tcRowSpan, 1, 25)
      Call .TableCell(2, tcRowSpan, 1, 26)
      Call .TableCell(2, tcRowSpan, 1, 27)
      Call .TableCell(2, tcRowSpan, 1, 28)
      Call .TableCell(2, tcRowSpan, 1, 29)
      Call .TableCell(2, tcRowSpan, 1, 30)
            
      Call .TableCell("Utilization", tcText, 1, 12)
      Call .TableCell("Cost", tcText, 1, 15)
      Call .TableCell("ชั่วโมงทำงาน", tcText, 1, 18)
      Call .TableCell("ชั่วโมงทำงาน", tcText, 1, 21)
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

Dim out_ORG_FULLCODE As String
Dim out_ORG_NAME As String
Dim out_DOH_NO As String
Dim out_EQ_TYPE_CODE As String
Dim out_EQ_TYPE_CAP_NAME As String
Dim out_EQ_MAKE_MODEL_NAME As String
Dim out_PURCHASE_AMOUNT As String
Dim out_VALUE_CURRENT As String
Dim out_SUM_AMOUNT As String
Dim out_EQ_IND_ID As String
Dim out_DEFINE_WORK_YEAR As String
Dim out_REAL_LIFE As String
Dim out_UTIL_RETRO_3_YEAR As String
Dim out_UTIL_RETRO_2_YEAR As String
Dim out_UTIL_RETRO_1_YEAR As String
Dim out_COST_RETRO_3_YEAR As String
Dim out_COST_RETRO_2_YEAR As String
Dim out_COST_RETRO_1_YEAR As String
Dim out_H_WORK_RETRO_3_YEAR As String
Dim out_H_WORK_RETRO_2_YEAR As String
Dim out_H_WORK_RETRO_1_YEAR As String
Dim out_STD_TIME As String
Dim out_CAN_OPERATE As String
Dim out_ESTIMATE_VALUE As String
Dim out_PER_VALUE As String
Dim out_EXCEED As String
Dim out_RESULT_APPROVE As String
Dim out_REASON_APPROVE As String
Dim out_CHANGE_VALUE_TO As String
Dim out_OFFICER_OPINION As String

Dim lng_ORG_FULLCODE As Long
Dim lng_ORG_NAME As Long
Dim lng_DOH_NO As Long
Dim lng_EQ_TYPE_CODE As Long
Dim lng_EQ_TYPE_CAP_NAME As Long
Dim lng_EQ_MAKE_MODEL_NAME As Long
Dim lng_PURCHASE_AMOUNT As Long
Dim lng_VALUE_CURRENT As Long
Dim lng_SUM_AMOUNT As Long
Dim lng_EQ_IND_ID As Long
Dim lng_DEFINE_WORK_YEAR As Long
Dim lng_REAL_LIFE As Long
Dim lng_UTIL_RETRO_3_YEAR As Long
Dim lng_UTIL_RETRO_2_YEAR As Long
Dim lng_UTIL_RETRO_1_YEAR As Long
Dim lng_COST_RETRO_3_YEAR As Long
Dim lng_COST_RETRO_2_YEAR As Long
Dim lng_COST_RETRO_1_YEAR As Long
Dim lng_H_WORK_RETRO_3_YEAR As Long
Dim lng_H_WORK_RETRO_2_YEAR As Long
Dim lng_H_WORK_RETRO_1_YEAR As Long
Dim lng_STD_TIME As Long
Dim lng_CAN_OPERATE As Long
Dim lng_ESTIMATE_VALUE As Long
Dim lng_PER_VALUE As Long
Dim lng_EXCEED As Long
Dim lng_RESULT_APPROVE As Long
Dim lng_REASON_APPROVE As Long
Dim lng_CHANGE_VALUE_TO As Long
Dim lng_OFFICER_OPINION As Long

Dim mServiceName As String

Dim in_BUDGET_EQUIP_TYPE As String
Dim in_BUDGET_YEAR As String
Dim in_TIMES_NO As String
Dim in_ORG_CODE_FROM As String
Dim in_ORG_CODE_TO As String
Dim in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String
Dim in_ORDER_FLAG As String
Dim in_FLAG_BEF_AFT As String

Dim blnEOF As Boolean
preview_report = False

   in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
   in_ORG_CODE_FROM = Format_Org(Trim$(mPara("ORG_CODE_FROM")), False)
'   If in_ORG_CODE_FROM <> "" Then
'      in_ORG_CODE_FROM = Replace(Trim$(mPara("ORG_CODE_SCODE_FROM")), "-", "")
'      in_ORG_CODE_FROM = Replace(in_ORG_CODE_FROM, "-", "")
'   End If
   in_ORG_CODE_TO = Format_Org(Trim$(mPara("ORG_CODE_TO")), False)
'   If in_ORG_CODE_TO <> "" Then
'      in_ORG_CODE_TO = Replace(Trim$(mPara("ORG_CODE_SCODE_TO")), "-", "")
'      in_ORG_CODE_TO = Replace(in_ORG_CODE_TO, "-", "")
'   End If
   in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
   in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
   in_TIMES_NO = Trim$(mPara("TIMES_NO"))
   in_ORDER_FLAG = Trim$(mPara("ORDER_FLAG"))
   in_FLAG_BEF_AFT = Trim$(mPara("FLAG_BEF_AFT"))
'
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
   If Not SASDAddVar(gSaSc, pSASD, "FLAG_BEF_AFT", in_FLAG_BEF_AFT) Then GoTo BEFORE_EXIT
   
   mServiceName = "E8_RepEMSR825"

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
out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
out_EQ_TYPE_CODE = SASDGetValue(gSaSc, rcode, "EQ_TYPE_CODE")
out_EQ_TYPE_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_CAP_NAME")
out_EQ_MAKE_MODEL_NAME = SASDGetValue(gSaSc, rcode, "EQ_MAKE_MODEL_NAME")
out_PURCHASE_AMOUNT = SASDGetValue(gSaSc, rcode, "PURCHASE_AMOUNT")
out_VALUE_CURRENT = SASDGetValue(gSaSc, rcode, "VALUE_CURRENT")
out_SUM_AMOUNT = SASDGetValue(gSaSc, rcode, "SUM_AMOUNT")
out_EQ_IND_ID = SASDGetValue(gSaSc, rcode, "EQ_IND_ID")
out_DEFINE_WORK_YEAR = SASDGetValue(gSaSc, rcode, "DEFINE_WORK_YEAR")
out_REAL_LIFE = SASDGetValue(gSaSc, rcode, "REAL_LIFE")
out_UTIL_RETRO_3_YEAR = SASDGetValue(gSaSc, rcode, "UTIL_RETRO_3_YEAR")
out_UTIL_RETRO_2_YEAR = SASDGetValue(gSaSc, rcode, "UTIL_RETRO_2_YEAR")
out_UTIL_RETRO_1_YEAR = SASDGetValue(gSaSc, rcode, "UTIL_RETRO_1_YEAR")
out_COST_RETRO_3_YEAR = SASDGetValue(gSaSc, rcode, "COST_RETRO_3_YEAR")
out_COST_RETRO_2_YEAR = SASDGetValue(gSaSc, rcode, "COST_RETRO_2_YEAR")
out_COST_RETRO_1_YEAR = SASDGetValue(gSaSc, rcode, "COST_RETRO_1_YEAR")
out_H_WORK_RETRO_3_YEAR = SASDGetValue(gSaSc, rcode, "H_WORK_RETRO_3_YEAR")
out_H_WORK_RETRO_2_YEAR = SASDGetValue(gSaSc, rcode, "H_WORK_RETRO_2_YEAR")
out_H_WORK_RETRO_1_YEAR = SASDGetValue(gSaSc, rcode, "H_WORK_RETRO_1_YEAR")
out_STD_TIME = SASDGetValue(gSaSc, rcode, "STD_TIME")
out_CAN_OPERATE = SASDGetValue(gSaSc, rcode, "CAN_OPERATE")
out_ESTIMATE_VALUE = SASDGetValue(gSaSc, rcode, "ESTIMATE_VALUE")
out_PER_VALUE = SASDGetValue(gSaSc, rcode, "PER_VALUE")
out_EXCEED = SASDGetValue(gSaSc, rcode, "EXCEED")
out_RESULT_APPROVE = SASDGetValue(gSaSc, rcode, "RESULT_APPROVE")
out_REASON_APPROVE = SASDGetValue(gSaSc, rcode, "REASON_APPROVE")
out_CHANGE_VALUE_TO = SASDGetValue(gSaSc, rcode, "CHANGE_VALUE_TO")
out_OFFICER_OPINION = SASDGetValue(gSaSc, rcode, "OFFICER_OPINION")

   lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim mReport(1) As TypeMachine

lng_ORG_FULLCODE = 1
lng_ORG_NAME = 1
lng_DOH_NO = 1
lng_EQ_TYPE_CODE = 1
lng_EQ_TYPE_CAP_NAME = 1
lng_EQ_MAKE_MODEL_NAME = 1
lng_PURCHASE_AMOUNT = 1
lng_VALUE_CURRENT = 1
lng_SUM_AMOUNT = 1
lng_EQ_IND_ID = 1
lng_DEFINE_WORK_YEAR = 1
lng_REAL_LIFE = 1
lng_UTIL_RETRO_3_YEAR = 1
lng_UTIL_RETRO_2_YEAR = 1
lng_UTIL_RETRO_1_YEAR = 1
lng_COST_RETRO_3_YEAR = 1
lng_COST_RETRO_2_YEAR = 1
lng_COST_RETRO_1_YEAR = 1
lng_H_WORK_RETRO_3_YEAR = 1
lng_H_WORK_RETRO_2_YEAR = 1
lng_H_WORK_RETRO_1_YEAR = 1
lng_STD_TIME = 1
lng_CAN_OPERATE = 1
lng_ESTIMATE_VALUE = 1
lng_PER_VALUE = 1
lng_EXCEED = 1
lng_RESULT_APPROVE = 1
lng_REASON_APPROVE = 1
lng_CHANGE_VALUE_TO = 1
lng_OFFICER_OPINION = 1

   Call SET_FormatPage

mORG_FULLCODE = Trim$(GetParam(out_ORG_FULLCODE, 1, blnEOF))
mOrg_Name = Trim$(GetParam(out_ORG_NAME, 1, blnEOF))
mDOH_NO = Trim$(GetParam(out_DOH_NO, 1, blnEOF))
mEQ_TYPE_CODE = Trim$(GetParam(out_EQ_TYPE_CODE, 1, blnEOF))
mEQ_TYPE_CAP_NAME = Trim$(GetParam(out_EQ_TYPE_CAP_NAME, 1, blnEOF))
mEQ_MAKE_MODEL_NAME = Trim$(GetParam(out_EQ_MAKE_MODEL_NAME, 1, blnEOF))
mPURCHASE_AMOUNT = Trim$(GetParam(out_PURCHASE_AMOUNT, 1, blnEOF))
mVALUE_CURRENT = Trim$(GetParam(out_VALUE_CURRENT, 1, blnEOF))
mSUM_AMOUNT = Trim$(GetParam(out_SUM_AMOUNT, 1, blnEOF))
mEQ_IND_ID = Trim$(GetParam(out_EQ_IND_ID, 1, blnEOF))
mDEFINE_WORK_YEAR = Trim$(GetParam(out_DEFINE_WORK_YEAR, 1, blnEOF))
mREAL_LIFE = Trim$(GetParam(out_REAL_LIFE, 1, blnEOF))
mUTIL_RETRO_3_YEAR = Trim$(GetParam(out_UTIL_RETRO_3_YEAR, 1, blnEOF))
mUTIL_RETRO_2_YEAR = Trim$(GetParam(out_UTIL_RETRO_2_YEAR, 1, blnEOF))
mUTIL_RETRO_1_YEAR = Trim$(GetParam(out_UTIL_RETRO_1_YEAR, 1, blnEOF))
mCOST_RETRO_3_YEAR = Trim$(GetParam(out_COST_RETRO_3_YEAR, 1, blnEOF))
mCOST_RETRO_2_YEAR = Trim$(GetParam(out_COST_RETRO_2_YEAR, 1, blnEOF))
mCOST_RETRO_1_YEAR = Trim$(GetParam(out_COST_RETRO_1_YEAR, 1, blnEOF))
mH_WORK_RETRO_3_YEAR = Trim$(GetParam(out_H_WORK_RETRO_3_YEAR, 1, blnEOF))
mH_WORK_RETRO_2_YEAR = Trim$(GetParam(out_H_WORK_RETRO_2_YEAR, 1, blnEOF))
mH_WORK_RETRO_1_YEAR = Trim$(GetParam(out_H_WORK_RETRO_1_YEAR, 1, blnEOF))
mSTD_TIME = Trim$(GetParam(out_STD_TIME, 1, blnEOF))
mCAN_OPERATE = Trim$(GetParam(out_CAN_OPERATE, 1, blnEOF))
mESTIMATE_VALUE = Trim$(GetParam(out_ESTIMATE_VALUE, 1, blnEOF))
mPER_VALUE = Trim$(GetParam(out_PER_VALUE, 1, blnEOF))
mEXCEED = Trim$(GetParam(out_EXCEED, 1, blnEOF))
mRESULT_APPROVE = Trim$(GetParam(out_RESULT_APPROVE, 1, blnEOF))
mREASON_APPROVE = Trim$(GetParam(out_REASON_APPROVE, 1, blnEOF))
mCHANGE_VALUE_TO = Trim$(GetParam(out_CHANGE_VALUE_TO, 1, blnEOF))
mOFFICER_OPINION = Trim$(GetParam(out_OFFICER_OPINION, 1, blnEOF))

   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 12 'G_FONTSIZEDETAIL
   mVSP.FontBold = G_FONTBOLDDETAIL
   For i = 1 To lngRowCount
   
      pData(CONST_NO) = i
      pData(CONST_ORG_FULLCODE) = Format_OrgAddress(Trim$(GetParam(out_ORG_FULLCODE, lng_ORG_FULLCODE, blnEOF)))
      pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(CONST_DOH_NO) = Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
      If pData(CONST_DOH_NO) <> "" Then
         pData(CONST_DOH_NO) = Format_Machine(Trim$(pData(CONST_DOH_NO)))
      End If
      pData(CONST_EQ_TYPE_CODE) = Format_Number(Trim$(GetParam(out_EQ_TYPE_CODE, lng_EQ_TYPE_CODE, blnEOF)), 2, True)
      pData(CONST_EQ_TYPE_CAP_NAME) = Format_Number(Trim$(GetParam(out_EQ_TYPE_CAP_NAME, lng_EQ_TYPE_CAP_NAME, blnEOF)), 2, True)
      pData(CONST_EQ_MAKE_MODEL_NAME) = Format_Number(Trim$(GetParam(out_EQ_MAKE_MODEL_NAME, lng_EQ_MAKE_MODEL_NAME, blnEOF)), 2, True)
      
      pData(CONST_PURCHASE_AMOUNT) = Format_Number(Trim$(GetParam(out_PURCHASE_AMOUNT, lng_PURCHASE_AMOUNT, blnEOF)), 2, True)
      pData(CONST_VALUE_CURRENT) = Format_Number(Trim$(GetParam(out_VALUE_CURRENT, lng_VALUE_CURRENT, blnEOF)), 2, True)
      pData(CONST_SUM_AMOUNT) = Format_Number(Trim$(GetParam(out_SUM_AMOUNT, lng_SUM_AMOUNT, blnEOF)), 2, True)
      
      pData(CONST_EQ_IND_ID) = Trim$(GetParam(out_EQ_IND_ID, lng_EQ_IND_ID, blnEOF))
      pData(CONST_DEFINE_WORK_YEAR) = Trim$(GetParam(out_DEFINE_WORK_YEAR, lng_DEFINE_WORK_YEAR, blnEOF))
      pData(CONST_REAL_LIFE) = Trim$(GetParam(out_REAL_LIFE, lng_REAL_LIFE, blnEOF))
      
      pData(CONST_UTIL_RETRO_3_YEAR) = Format_Number(Trim$(GetParam(out_UTIL_RETRO_3_YEAR, lng_UTIL_RETRO_3_YEAR, blnEOF)), 2, True)
      pData(CONST_UTIL_RETRO_2_YEAR) = Format_Number(Trim$(GetParam(out_UTIL_RETRO_2_YEAR, lng_UTIL_RETRO_2_YEAR, blnEOF)), 2, True)
      pData(CONST_UTIL_RETRO_1_YEAR) = Format_Number(Trim$(GetParam(out_UTIL_RETRO_1_YEAR, lng_UTIL_RETRO_1_YEAR, blnEOF)), 2, True)

      pData(CONST_COST_RETRO_3_YEAR) = Format_Number(Trim$(GetParam(out_COST_RETRO_3_YEAR, lng_COST_RETRO_3_YEAR, blnEOF)), 2, True)
      pData(CONST_COST_RETRO_2_YEAR) = Format_Number(Trim$(GetParam(out_COST_RETRO_2_YEAR, lng_COST_RETRO_2_YEAR, blnEOF)), 2, True)
      pData(CONST_COST_RETRO_1_YEAR) = Format_Number(Trim$(GetParam(out_COST_RETRO_1_YEAR, lng_COST_RETRO_1_YEAR, blnEOF)), 2, True)

      pData(CONST_H_WORK_RETRO_3_YEAR) = Format_Number(Trim$(GetParam(out_H_WORK_RETRO_3_YEAR, lng_H_WORK_RETRO_3_YEAR, blnEOF)), 0, True)
      pData(CONST_H_WORK_RETRO_2_YEAR) = Format_Number(Trim$(GetParam(out_H_WORK_RETRO_2_YEAR, lng_H_WORK_RETRO_2_YEAR, blnEOF)), 0, True)
      pData(CONST_H_WORK_RETRO_1_YEAR) = Format_Number(Trim$(GetParam(out_H_WORK_RETRO_1_YEAR, lng_H_WORK_RETRO_1_YEAR, blnEOF)), 0, True)
      
      pData(CONST_STD_TIME) = Format_Number(Trim$(GetParam(out_STD_TIME, lng_STD_TIME, blnEOF)), 0, True)
      
      pData(CONST_CAN_OPERATE) = Trim$(GetParam(out_CAN_OPERATE, lng_CAN_OPERATE, blnEOF))
      
      pData(CONST_ESTIMATE_VALUE) = Format_Number(Trim$(GetParam(out_ESTIMATE_VALUE, lng_ESTIMATE_VALUE, blnEOF)), 0, True)
      pData(CONST_PER_VALUE) = Format_Number(Trim$(GetParam(out_PER_VALUE, lng_PER_VALUE, blnEOF)), 0, True)
      
      pData(CONST_EXCEED) = Format_Number(Trim$(GetParam(out_EXCEED, lng_EXCEED, blnEOF)), 1, True)
      
      pData(CONST_RESULT_APPROVE) = Trim$(GetParam(out_RESULT_APPROVE, lng_RESULT_APPROVE, blnEOF))
      pData(CONST_REASON_APPROVE) = Trim$(GetParam(out_REASON_APPROVE, lng_REASON_APPROVE, blnEOF))
      pData(CONST_CHANGE_VALUE_TO) = Format_Number(Trim$(GetParam(out_CHANGE_VALUE_TO, lng_CHANGE_VALUE_TO, blnEOF)), 0, True)
      pData(CONST_OFFICER_OPINION) = Trim$(GetParam(out_OFFICER_OPINION, lng_OFFICER_OPINION, blnEOF))

      Call GetData(pData)
      Call PrintDetail(i)
      
'      If i = 3 Then
'      End If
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
   mVSP.FontSize = 10 'G_FONTSIZEDETAIL
   mVSP.FontBold = G_FONTBOLDDETAIL
   StartY = 5500

   sDetail = mReport(1).No & "|"
   sDetail = sDetail & mReport(1).ORG_FULLCODE & vbCrLf & mReport(1).Org_Name & "|"
   sDetail = sDetail & mReport(1).DOH_NO & "|"
   sDetail = sDetail & mReport(1).EQ_TYPE_CAP_NAME & "|"
   sDetail = sDetail & mReport(1).EQ_MAKE_MODEL_NAME & "|"
   
   sDetail = sDetail & mReport(1).PURCHASE_AMOUNT & "|"
   sDetail = sDetail & mReport(1).VALUE_CURRENT & "|"
   sDetail = sDetail & mReport(1).SUM_AMOUNT & "|"
   
   
   sDetail = sDetail & mReport(1).EQ_IND_ID & "|"
   sDetail = sDetail & mReport(1).DEFINE_WORK_YEAR & "|"
   sDetail = sDetail & mReport(1).REAL_LIFE & "|"
   
   sDetail = sDetail & mReport(1).UTIL_RETRO_3_YEAR & "|"
   sDetail = sDetail & mReport(1).UTIL_RETRO_2_YEAR & "|"
   sDetail = sDetail & mReport(1).UTIL_RETRO_1_YEAR & "|"
   
   sDetail = sDetail & mReport(1).COST_RETRO_3_YEAR & "|"
   sDetail = sDetail & mReport(1).COST_RETRO_2_YEAR & "|"
   sDetail = sDetail & mReport(1).COST_RETRO_1_YEAR & "|"
   
   sDetail = sDetail & mReport(1).H_WORK_RETRO_3_YEAR & "|"
   sDetail = sDetail & mReport(1).H_WORK_RETRO_2_YEAR & "|"
   sDetail = sDetail & mReport(1).H_WORK_RETRO_1_YEAR & "|"
   
   sDetail = sDetail & mReport(1).STD_TIME & "|ชม.|"
   
   sDetail = sDetail & mReport(1).CAN_OPERATE & "|"
   sDetail = sDetail & mReport(1).ESTIMATE_VALUE & "|"
   sDetail = sDetail & mReport(1).PER_VALUE & "|"
   sDetail = sDetail & mReport(1).EXCEED & "|"
   sDetail = sDetail & mReport(1).RESULT_APPROVE & "|"
   sDetail = sDetail & mReport(1).REASON_APPROVE & "|"
   sDetail = sDetail & mReport(1).CHANGE_VALUE_TO & "|"
   sDetail = sDetail & mReport(1).OFFICER_OPINION & VSP_NEW_LINE

mORG_FULLCODE = mReport(0).ORG_FULLCODE
mOrg_Name = mReport(1).Org_Name
mDOH_NO = mReport(1).DOH_NO
mEQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
mEQ_TYPE_CAP_NAME = mReport(1).EQ_TYPE_CAP_NAME
mEQ_MAKE_MODEL_NAME = mReport(1).EQ_MAKE_MODEL_NAME
mPURCHASE_AMOUNT = mReport(1).PURCHASE_AMOUNT
mVALUE_CURRENT = mReport(1).VALUE_CURRENT
mSUM_AMOUNT = mReport(1).SUM_AMOUNT
mEQ_IND_ID = mReport(1).EQ_IND_ID
mDEFINE_WORK_YEAR = mReport(1).DEFINE_WORK_YEAR
mREAL_LIFE = mReport(1).REAL_LIFE
mUTIL_RETRO_3_YEAR = mReport(1).UTIL_RETRO_3_YEAR
mUTIL_RETRO_2_YEAR = mReport(1).UTIL_RETRO_2_YEAR
mUTIL_RETRO_1_YEAR = mReport(1).UTIL_RETRO_1_YEAR
mCOST_RETRO_3_YEAR = mReport(1).COST_RETRO_3_YEAR
mCOST_RETRO_2_YEAR = mReport(1).COST_RETRO_2_YEAR
mCOST_RETRO_1_YEAR = mReport(1).COST_RETRO_1_YEAR
mH_WORK_RETRO_3_YEAR = mReport(1).H_WORK_RETRO_3_YEAR
mH_WORK_RETRO_2_YEAR = mReport(1).H_WORK_RETRO_2_YEAR
mH_WORK_RETRO_1_YEAR = mReport(1).H_WORK_RETRO_1_YEAR
mSTD_TIME = mReport(1).STD_TIME
mCAN_OPERATE = mReport(1).CAN_OPERATE
mESTIMATE_VALUE = mReport(1).ESTIMATE_VALUE
mPER_VALUE = mReport(1).PER_VALUE
mEXCEED = mReport(1).EXCEED
mRESULT_APPROVE = mReport(1).RESULT_APPROVE
mREASON_APPROVE = mReport(1).REASON_APPROVE
mCHANGE_VALUE_TO = mReport(1).CHANGE_VALUE_TO
mOFFICER_OPINION = mReport(1).OFFICER_OPINION

   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + mLineDiff))
   Call mVSP.AddTable_MAdj(CONST_FORMAT_DETAIL_TABLE, sDetail, mCol, "0|0.85|1|0|0|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1|1")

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
   mReport(0).DOH_NO = mReport(1).DOH_NO
   mReport(0).EQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
   mReport(0).EQ_TYPE_CAP_NAME = mReport(1).EQ_TYPE_CAP_NAME
   mReport(0).EQ_MAKE_MODEL_NAME = mReport(1).EQ_MAKE_MODEL_NAME
   mReport(0).PURCHASE_AMOUNT = mReport(1).PURCHASE_AMOUNT
   mReport(0).VALUE_CURRENT = mReport(1).VALUE_CURRENT
   mReport(0).SUM_AMOUNT = mReport(1).SUM_AMOUNT
   mReport(0).EQ_IND_ID = mReport(1).EQ_IND_ID
   mReport(0).DEFINE_WORK_YEAR = mReport(1).DEFINE_WORK_YEAR
   mReport(0).REAL_LIFE = mReport(1).REAL_LIFE
   mReport(0).UTIL_RETRO_3_YEAR = mReport(1).UTIL_RETRO_3_YEAR
   mReport(0).UTIL_RETRO_2_YEAR = mReport(1).UTIL_RETRO_2_YEAR
   mReport(0).UTIL_RETRO_1_YEAR = mReport(1).UTIL_RETRO_1_YEAR
   mReport(0).COST_RETRO_3_YEAR = mReport(1).COST_RETRO_3_YEAR
   mReport(0).COST_RETRO_2_YEAR = mReport(1).COST_RETRO_2_YEAR
   mReport(0).COST_RETRO_1_YEAR = mReport(1).COST_RETRO_1_YEAR
   mReport(0).H_WORK_RETRO_3_YEAR = mReport(1).H_WORK_RETRO_3_YEAR
   mReport(0).H_WORK_RETRO_2_YEAR = mReport(1).H_WORK_RETRO_2_YEAR
   mReport(0).H_WORK_RETRO_1_YEAR = mReport(1).H_WORK_RETRO_1_YEAR
   mReport(0).STD_TIME = mReport(1).STD_TIME
   mReport(0).CAN_OPERATE = mReport(1).CAN_OPERATE
   mReport(0).ESTIMATE_VALUE = mReport(1).ESTIMATE_VALUE
   mReport(0).PER_VALUE = mReport(1).PER_VALUE
   mReport(0).EXCEED = mReport(1).EXCEED
   mReport(0).RESULT_APPROVE = mReport(1).RESULT_APPROVE
   mReport(0).REASON_APPROVE = mReport(1).REASON_APPROVE
   mReport(0).CHANGE_VALUE_TO = mReport(1).CHANGE_VALUE_TO
   mReport(0).OFFICER_OPINION = mReport(1).OFFICER_OPINION

   mReport(1).No = pData(CONST_NO)
   mReport(1).ORG_FULLCODE = pData(CONST_ORG_FULLCODE)
   mReport(1).Org_Name = pData(CONST_ORG_NAME)
   mReport(1).DOH_NO = pData(CONST_DOH_NO)
   mReport(1).EQ_TYPE_CODE = pData(CONST_EQ_TYPE_CODE)
   mReport(1).EQ_TYPE_CAP_NAME = pData(CONST_EQ_TYPE_CAP_NAME)
   mReport(1).EQ_MAKE_MODEL_NAME = pData(CONST_EQ_MAKE_MODEL_NAME)
   mReport(1).PURCHASE_AMOUNT = pData(CONST_PURCHASE_AMOUNT)
   mReport(1).VALUE_CURRENT = pData(CONST_VALUE_CURRENT)
   mReport(1).SUM_AMOUNT = pData(CONST_SUM_AMOUNT)
   mReport(1).EQ_IND_ID = pData(CONST_EQ_IND_ID)
   mReport(1).DEFINE_WORK_YEAR = pData(CONST_DEFINE_WORK_YEAR)
   mReport(1).REAL_LIFE = pData(CONST_REAL_LIFE)
   mReport(1).UTIL_RETRO_3_YEAR = pData(CONST_UTIL_RETRO_3_YEAR)
   mReport(1).UTIL_RETRO_2_YEAR = pData(CONST_UTIL_RETRO_2_YEAR)
   mReport(1).UTIL_RETRO_1_YEAR = pData(CONST_UTIL_RETRO_1_YEAR)
   mReport(1).COST_RETRO_3_YEAR = pData(CONST_COST_RETRO_3_YEAR)
   mReport(1).COST_RETRO_2_YEAR = pData(CONST_COST_RETRO_2_YEAR)
   mReport(1).COST_RETRO_1_YEAR = pData(CONST_COST_RETRO_1_YEAR)
   mReport(1).H_WORK_RETRO_3_YEAR = pData(CONST_H_WORK_RETRO_3_YEAR)
   mReport(1).H_WORK_RETRO_2_YEAR = pData(CONST_H_WORK_RETRO_2_YEAR)
   mReport(1).H_WORK_RETRO_1_YEAR = pData(CONST_H_WORK_RETRO_1_YEAR)
   mReport(1).STD_TIME = pData(CONST_STD_TIME)
   mReport(1).CAN_OPERATE = pData(CONST_CAN_OPERATE)
   mReport(1).ESTIMATE_VALUE = pData(CONST_ESTIMATE_VALUE)
   mReport(1).PER_VALUE = pData(CONST_PER_VALUE)
   mReport(1).EXCEED = pData(CONST_EXCEED)
   mReport(1).RESULT_APPROVE = pData(CONST_RESULT_APPROVE)
   mReport(1).REASON_APPROVE = pData(CONST_REASON_APPROVE)
   mReport(1).CHANGE_VALUE_TO = pData(CONST_CHANGE_VALUE_TO)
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

