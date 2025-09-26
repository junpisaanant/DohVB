VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR309"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR309"
Private Const SCREEN_ID As String = "EMSR309"
Private Const REPORT_NAME As String = "รายงานแสดงเครื่องจักร/ยานพาหนะที่เข้ารับบริการ"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
'Private Const_HighFont As Long

Private Const CONST_FORMAT_TABLE = "^12|^25|^45|^25|^25|^14|^20|^20|^23|^20|^20|^20|^33" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "^12|^25|<45|<25|<25|^14|^20|^20|>23|>20|>20|>20|<33" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT = "<30|^35|>35" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT = "<15|<85" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT2 = "<99|<1" & VSP_NEW_LINE


'************************************
Private Total_Sum_Petrol As Long   '*
Private Total_Sum_Part As Long     '*
Private Total_Sum_Labour As Long   '*
Private Total_All As Long          '*
'************************************

Private Type EMSR309
   ROW_COUNT As String
   DOH_NO As String
   EQ_TYPE_NAME As String
   EQ_MAKE_NAME As String
   EQ_MODEL_NAME As String
   SERVICE_CODE As String
   CLOSE_DATE As String
   DOC_NO As String
   METER_ACTUAL_T As String
   METER_ACTUAL_D As String
   SUM_PETROL As String
   SUM_PART As String
   SUM_LABOUR As String
   SUM_PRIVATE As String
   SERVICE_TYPE As String
   ORG_CODE_OPERATE As String
   SERVICE_CAR As String
End Type

Private mBudgetEquipTypeDesc As String

Private mReport As EMSR309

Private Const CONST_COL_COUNT = 17
Private Const CONST_ROW_COUNT = 0                  'จำนวน Record   Number (5)
Private Const CONST_DOH_NO = 1                     '[N]  หมายเลขเครื่องจักร   VarChar2(14)
Private Const CONST_EQ_TYPE_NAME = 2               '[N]   ประเภทเครื่องจักร VarChar2(50)
Private Const CONST_EQ_MAKE_NAME = 3               '[N]   ยี่ห้อ   VarChar2(50)
Private Const CONST_EQ_MODEL_NAME = 4              '[N]  รุ่น  VarChar2(50)
Private Const CONST_SERVICE_CODE = 5               '[N]  รหัสบริการ  Char(2)
Private Const CONST_CLOSE_DATE = 6                 '[N] วันที่ปิดงาน(ตารางบริการ)  Date
Private Const CONST_DOC_NO = 7                     '[N]   เลขที่ใบสั่งบริการ   VarChar2(20)
Private Const CONST_METER_ACTUAL_T = 8             '[N]   มิเตอร์สะสมเมื่อบริการ  Number(9)
Private Const CONST_METER_ACTUAL_D = 9             '[N]   มิเตอร์หน้าปัดเมื่อบริการ  Number(9)
Private Const CONST_SUM_PETROL = 10                '[N] ค่าน้ำมัน   Number(16,2)
Private Const CONST_SUM_PART = 11                  '[N]   ค่าอะไหล่   Number(16,2)
Private Const CONST_SUM_LABOUR = 12                '[N] ค่าแรง   Number(16,2)
Private Const CONST_SUM_PRIVATE = 13               '[N]   ค่าจ้าง  Number(16,2)
Private Const CONST_SERVICE_TYPE = 14              '[N]   ประเภทใบสั่งบริการA: หน่วยบริการ B: รถบริการC: รถในประกัน D: จ้างบริการ Char(1)
Private Const CONST_ORG_CODE_OPERATE = 15          '[N]  ถึงหน่วยงาน VarChar2(5)
Private Const CONST_SERVICE_CAR = 16               '[N] หมายเลขรถบริการ   VarChar2(14)

Private mblLastPage As Boolean

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mPara = New Collection
   
   mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   If Not mPara Is Nothing Then Set mPara = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle

   Call mPara.Add(Item, Key)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
   err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CGrdArray)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_CGridArray")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_CGridArray", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_clsReport_CGridArrayIndex")
   err.Raise gErrhandler.LastErrNo, "PropLet_clsReport_CGridArrayIndex", gErrhandler.LastErrMsg
End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
Dim i As Long
   For i = 1 To mPara.count
      mPara.Remove (i)
   Next
   Set mPara = Nothing
   Set mPara = New Collection
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
   err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   If mVSP Is Nothing Then GoTo BEFORE_EXIT
   clsReport_Previews = Preview_Report(errcode)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle

   Set mVSP = RHS

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property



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

   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If


   Call PrintHeaderReport
   Call PrintCondition
   Call PrintHeaderTable
'   Call PrintFooter
   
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

Private Function Preview_Report(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData() As String
Dim ServiceName As String
Dim blnEOF As Boolean
Dim i As Long

Dim in_BUDGET_EQUIP_TYPE As String           'ประเภทเงินF ในเงินทุน B นอกเงินทุน  Char(1)
Dim in_ORG_ID   As String                    'Id หน่วยงาน Number(9)
Dim in_SERVICE_TYPE   As String              'ประเภทใบสั่งบริการ A: หน่วยบริการ B: รถบริการC: รถในประกัน D: จ้างบริการ   Char(1)
Dim in_DOH_ID_CAR  As String                 'Id รกบริการ Number(9)
Dim in_START_CLOSE_DATE  As String           'วันที่ปิดงาน จาก  Date
Dim in_END_CLOSE_DATE As String              'วันที่ปิดงานถึง   Date

Dim out_row_count As String                  'จำนวน Record   Number (5)
Dim out_doh_no As String                     '[N]  หมายเลขเครื่องจักร   VarChar2(14)
Dim out_EQ_TYPE_NAME As String               '[N]   ประเภทเครื่องจักร VarChar2(50)
Dim out_EQ_MAKE_NAME As String               '[N]   ยี่ห้อ   VarChar2(50)
Dim out_EQ_MODEL_NAME As String              '[N]  รุ่น  VarChar2(50)
Dim out_SERVICE_CODE As String               '[N]  รหัสบริการ  Char(2)
Dim out_CLOSE_DATE As String                 '[N] วันที่ปิดงาน(ตารางบริการ)  Date
Dim out_DOC_NO As String                     '[N]   เลขที่ใบสั่งบริการ   VarChar2(20)
Dim out_METER_ACTUAL_T As String             '[N]   มิเตอร์สะสมเมื่อบริการ  Number(9)
Dim out_METER_ACTUAL_D As String             '[N]   มิเตอร์หน้าปัดเมื่อบริการ  Number(9)
Dim out_SUM_PETROL As String                 '[N] ค่าน้ำมัน   Number(16,2)
Dim out_SUM_PART As String                   '[N]   ค่าอะไหล่   Number(16,2)
Dim out_SUM_LABOUR As String                 '[N] ค่าแรง   Number(16,2)
Dim out_SUM_PRIVATE As String                '[N]   ค่าจ้าง  Number(16,2)
Dim out_SERVICE_TYPE As String               '[N]   ประเภทใบสั่งบริการA: หน่วยบริการ B: รถบริการC: รถในประกัน D: จ้างบริการ Char(1)
Dim out_ORG_CODE_OPERATE As String           '[N]  ถึงหน่วยงาน VarChar2(5)
Dim out_SERVICE_CAR As String                '[N] หมายเลขรถบริการ   VarChar2(14)

Dim in_DOH_NO As String
Dim in_FROM_ORG_ID As String
Dim in_TO_ORG_ID As String
Dim in_FROM_EQ_TYPE_CODE As String
Dim in_TO_EQ_TYPE_CODE As String

Dim lng_doh_no As Long
Dim lng_EQ_TYPE_NAME As Long
Dim lng_EQ_MAKE_NAME As Long
Dim lng_EQ_MODEL_NAME As Long
Dim lng_SERVICE_CODE As Long
Dim lng_CLOSE_DATE As Long
Dim lng_DOC_NO As Long
Dim lng_METER_ACTUAL_T As Long
Dim lng_METER_ACTUAL_D As Long
Dim lng_SUM_PETROL As Long
Dim lng_SUM_PART As Long
Dim lng_SUM_LABOUR As Long
Dim lng_SUM_PRIVATE As Long
Dim lng_SERVICE_TYPE As Long
Dim lng_ORG_CODE_OPERATE As Long
Dim lng_SERVICE_CAR As Long

   lng_doh_no = 1
   lng_EQ_TYPE_NAME = 1
   lng_EQ_MAKE_NAME = 1
   lng_EQ_MODEL_NAME = 1
   lng_SERVICE_CODE = 1
   lng_CLOSE_DATE = 1
   lng_DOC_NO = 1
   lng_METER_ACTUAL_T = 1
   lng_METER_ACTUAL_D = 1
   lng_SUM_PETROL = 1
   lng_SUM_PART = 1
   lng_SUM_LABOUR = 1
   lng_SUM_PRIVATE = 1
   lng_SERVICE_TYPE = 1
   lng_ORG_CODE_OPERATE = 1
   lng_SERVICE_CAR = 1

   Preview_Report = False

   in_BUDGET_EQUIP_TYPE = Trim$(mPara("BUDGET_EQUIP_TYPE"))
   in_FROM_ORG_ID = mPara("FROM_ORG_ID")
   in_TO_ORG_ID = mPara("TO_ORG_ID")
   in_FROM_EQ_TYPE_CODE = mPara("FROM_EQ_TYPE_CODE")
   in_TO_EQ_TYPE_CODE = mPara("TO_EQ_TYPE_CODE")
   in_DOH_NO = mPara("DOH_NO")
   in_SERVICE_TYPE = Trim$(mPara("SERVICE_TYPE"))
   in_DOH_ID_CAR = Trim$(mPara("DOH_ID_CAR"))
   in_START_CLOSE_DATE = DateDMY2YMD(Trim$(mPara("START_CLOSE_DATE")))
   in_END_CLOSE_DATE = DateDMY2YMD(Trim$(mPara("END_CLOSE_DATE")))

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_ID", in_FROM_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TO_ORG_ID", in_TO_ORG_ID) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(in_FROM_EQ_TYPE_CODE)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_EQ_TYPE_CODE", in_FROM_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_TO_EQ_TYPE_CODE)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "TO_EQ_TYPE_CODE", in_TO_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOH_NO", Replace(in_DOH_NO, "-", "")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "START_CLOSE_DATE", in_START_CLOSE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "END_CLOSE_DATE", in_END_CLOSE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Trim$(in_SERVICE_TYPE) <> "ALL" Then
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_TYPE", in_SERVICE_TYPE) Then GoTo BEFORE_EXIT
   End If
   If in_DOH_ID_CAR <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_ID_CAR", in_DOH_ID_CAR) Then GoTo BEFORE_EXIT
   End If

   ServiceName = "E3_RepEMSR309"
   If Not CallService(gSASc, ServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   out_row_count = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   out_doh_no = SASDGetValue(gSASc, rcode, "DOH_NO")
   out_EQ_TYPE_NAME = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
   out_EQ_MAKE_NAME = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
   out_EQ_MODEL_NAME = SASDGetValue(gSASc, rcode, "EQ_MODEL_NAME")
   out_SERVICE_CODE = SASDGetValue(gSASc, rcode, "SERVICE_CODE")
   out_CLOSE_DATE = SASDGetValue(gSASc, rcode, "CLOSE_DATE")
   out_DOC_NO = SASDGetValue(gSASc, rcode, "DOC_NO")
   out_METER_ACTUAL_T = SASDGetValue(gSASc, rcode, "METER_ACTUAL_T")
   out_METER_ACTUAL_D = SASDGetValue(gSASc, rcode, "METER_ACTUAL_D")
   out_SUM_PETROL = SASDGetValue(gSASc, rcode, "SUM_PETROL")
   out_SUM_PART = SASDGetValue(gSASc, rcode, "SUM_PART")
   out_SUM_LABOUR = SASDGetValue(gSASc, rcode, "SUM_LABOUR")
   out_SUM_PRIVATE = SASDGetValue(gSASc, rcode, "SUM_PRIVATE")
   out_SERVICE_TYPE = SASDGetValue(gSASc, rcode, "SERVICE_TYPE")
   out_ORG_CODE_OPERATE = SASDGetValue(gSASc, rcode, "ORG_CODE_OPERATE")
   out_SERVICE_CAR = SASDGetValue(gSASc, rcode, "SERVICE_CAR")

   Call SetFormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   ReDim pData(CONST_COL_COUNT - 1)

   For i = 1 To val(out_row_count)
      pData(CONST_ROW_COUNT) = out_row_count
      pData(CONST_DOH_NO) = Format_Machine(Trim$(GetParam(out_doh_no, lng_doh_no, blnEOF)))
      pData(CONST_EQ_TYPE_NAME) = Trim$(GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF))
      pData(CONST_EQ_MAKE_NAME) = Trim$(GetParam(out_EQ_MAKE_NAME, lng_EQ_MAKE_NAME, blnEOF))
      pData(CONST_EQ_MODEL_NAME) = Trim$(GetParam(out_EQ_MODEL_NAME, lng_EQ_MODEL_NAME, blnEOF))
      pData(CONST_SERVICE_CODE) = Trim$(GetParam(out_SERVICE_CODE, lng_SERVICE_CODE, blnEOF))
      pData(CONST_CLOSE_DATE) = ThaiDate(Trim$(GetParam(out_CLOSE_DATE, lng_CLOSE_DATE, blnEOF)))
      pData(CONST_DOC_NO) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      pData(CONST_METER_ACTUAL_T) = Trim$(GetParam(out_METER_ACTUAL_T, lng_METER_ACTUAL_T, blnEOF))
      pData(CONST_METER_ACTUAL_D) = Trim$(GetParam(out_METER_ACTUAL_D, lng_METER_ACTUAL_D, blnEOF))
      pData(CONST_SUM_PETROL) = Format_Number(Trim$(GetParam(out_SUM_PETROL, lng_SUM_PETROL, blnEOF)))
      pData(CONST_SUM_PART) = Format_Number(Trim$(GetParam(out_SUM_PART, lng_SUM_PART, blnEOF)))
      pData(CONST_SUM_LABOUR) = Format_Number(Trim$(GetParam(out_SUM_LABOUR, lng_SUM_LABOUR, blnEOF)))
      pData(CONST_SUM_PRIVATE) = Trim$(GetParam(out_SUM_PRIVATE, lng_SUM_PRIVATE, blnEOF))
      pData(CONST_SERVICE_TYPE) = Trim$(GetParam(out_SERVICE_TYPE, lng_SERVICE_TYPE, blnEOF))
      pData(CONST_ORG_CODE_OPERATE) = Trim$(GetParam(out_ORG_CODE_OPERATE, lng_ORG_CODE_OPERATE, blnEOF))
      pData(CONST_SERVICE_CAR) = Format_Machine(Trim$(GetParam(out_SERVICE_CAR, lng_SERVICE_CAR, blnEOF)))

      Call GetData(pData)
      Call PrintDetail(i)

   Next
   Call PrintTotal
   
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

Private Sub SetFormatPage()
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
   Call gErrhandler.LogError(MODULE_NAME, "SetFormatPage")
   err.Raise gErrhandler.LastErrNo, "SetFormatPage", gErrhandler.LastErrMsg
End Sub
Private Sub PrintHeaderReport()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

Dim sCaption1 As String
Dim sCaption2 As String
Dim sCaption3 As String
Dim sCaption4 As String

'   sCaption1 = "|" & REPORT_NAME & "|หน้าที่" & space$(2) & mVSP.CurrentPage & ";"
   sCaption1 = "|" & REPORT_NAME & "|" & VSP_NEW_LINE
   If Len(mPara("START_CLOSE_DATE")) > 0 And Len(mPara("END_CLOSE_DATE")) > 0 Then
      sCaption2 = mBudgetEquipTypeDesc & "|วันที่" & space$(2) & mPara("START_CLOSE_DATE") & space$(2) & "ถึง" & space$(2) & mPara("END_CLOSE_DATE") & "|วันที่พิมพ์ :" & space$(2) & Left$(mPara("DATETIME"), 16) & VSP_NEW_LINE
   Else
      sCaption2 = mBudgetEquipTypeDesc & "||วันที่พิมพ์ :" & space$(2) & Left$(mPara("DATETIME"), 16) & VSP_NEW_LINE
   End If

With mVSP
      
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP  ' 16
      .FontBold = G_FONTBOLDTOP
      .TableBorder = tbNone
     
     
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption1, mCol, , , , , False, True)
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




Private Sub PrintCondition()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption As String
Dim sCaption2 As String

Dim blPrintCondition As Boolean 'Flag Print "เงื่อนไข"
Dim sCondition As String

   sCaption = "ศูนย์เครื่องจักรกล จาก " & mPara("ORG_CODE_SCODE") & " : " & mPara("ORG_NAME") & " ถึง " & mPara("ORG_CODE_SCODE_TO") & " : " & mPara("ORG_NAME_TO")
   Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT2, " ", sCaption & "|", mCol, , , , , , True)
With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
'
   .TableBorder = tbNone
   .FontSize = 12 'G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   .FontBold = G_FONTBOLDHEADER
   
   
   If mPara("SERVICE_TYPE") <> "" Then
      If mPara("SERVICE_TYPE") = "ALL" Then
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|ประเภทใบสั่งบริการ : " & "ทั้งหมด", mCol, , , , , , True)
      Else
         If mPara("SERVICE_TYPE") = SEVICE_TYPE_CAR_FLAG Then
            Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|ประเภทใบสั่งบริการ : " & GetServiceTypeDesc2(mPara("SERVICE_TYPE")) & " " & mPara("DOH_NO_CAR"), mCol, , , , , , True)
         Else
            Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|ประเภทใบสั่งบริการ : " & GetServiceTypeDesc2(mPara("SERVICE_TYPE")), mCol, , , , , , True)
         End If
      End If
   End If

   

   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder

End With
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCondition")
   err.Raise gErrhandler.LastErrNo, "PrintCondition", gErrhandler.LastErrMsg
End Sub
Private Sub PrintHeaderTable()
On Error GoTo ErrHandle

Dim sCaption As String
   mVSP.TableBorder = tbAll
   mVSP.FontSize = 12
   
   sCaption = "ลำดับที่|รหัสเครื่องจักรกล|ประเภทเครื่องจักรกล|ยี่ห้อ|รุ่น|รหัสบริการ|วันที่แล้วเสร็จ|เลขที่ใบสั่งบริการ|มิเตอร์ที่ทำการบริการ|"
   sCaption = sCaption & "ค่าน้ำมัน" & vbCrLf & "หล่อลื่น|ค่าอะไหล่และวัสดุ|แรงงาน|ประเภทใบสั่งบริการ"
   Call mVSP.AddTable(CONST_FORMAT_TABLE, "", sCaption, mCol, , , , , , True)
   
   mVSP.TableBorder = tbNone

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub
Private Sub GetData(pData() As String)
On Error GoTo ErrHandle

     mReport.ROW_COUNT = pData(CONST_ROW_COUNT)
     mReport.DOH_NO = pData(CONST_DOH_NO)
     mReport.EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
     mReport.EQ_MAKE_NAME = pData(CONST_EQ_MAKE_NAME)
     mReport.EQ_MODEL_NAME = pData(CONST_EQ_MODEL_NAME)
     mReport.SERVICE_CODE = pData(CONST_SERVICE_CODE)
     mReport.CLOSE_DATE = pData(CONST_CLOSE_DATE)
     mReport.DOC_NO = pData(CONST_DOC_NO)
     mReport.METER_ACTUAL_T = pData(CONST_METER_ACTUAL_T)
     mReport.METER_ACTUAL_D = pData(CONST_METER_ACTUAL_D)
     mReport.SUM_PETROL = pData(CONST_SUM_PETROL)
     mReport.SUM_PART = pData(CONST_SUM_PART)
     mReport.SUM_LABOUR = pData(CONST_SUM_LABOUR)
     mReport.SUM_PRIVATE = pData(CONST_SUM_PRIVATE)
     mReport.SERVICE_TYPE = pData(CONST_SERVICE_TYPE)
     mReport.ORG_CODE_OPERATE = pData(CONST_ORG_CODE_OPERATE)
     mReport.SERVICE_CAR = pData(CONST_SERVICE_CAR)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub
Private Sub PrintDetail(ByVal index As Long)
On Error GoTo ErrHandle

Dim sDetail As String
Dim METER As String
'Dim CurY As Long
Dim servicetype As String
   Select Case Trim$(mReport.SERVICE_TYPE)
      Case "A"
         servicetype = "บริการการประจำหน่วย"
      Case "B"
         If mReport.SERVICE_CAR <> "" Then
            servicetype = "รถ " & mReport.SERVICE_CAR
         Else
            servicetype = "รถบริการ"
         End If
      Case "C"
         servicetype = "รถในประกัน"
      Case "D"
         servicetype = "จ้างบริการ"
   End Select
   METER = FormatMeter(mReport.METER_ACTUAL_T, mReport.METER_ACTUAL_D)
   sDetail = str(index) & "|" & mReport.DOH_NO & "|" & mReport.EQ_TYPE_NAME & "|" & mReport.EQ_MAKE_NAME & "|" & mReport.EQ_MODEL_NAME
   sDetail = sDetail & "|" & mReport.SERVICE_CODE & "|" & mReport.CLOSE_DATE & "|" & mReport.DOC_NO & "|" & METER & "|" & mReport.SUM_PETROL
   sDetail = sDetail & "|" & mReport.SUM_PART & "|" & mReport.SUM_LABOUR & "|" & servicetype
   With mVSP
      .FontSize = 12
      .FontBold = False
      .TableBorder = tbNone
'      CurY = mVSP.currentY
      
'      If Index <> val(mreport.ROW_COUNT) Then
'         If .currentY + Const_HighFont > .PageHeight - .MarginBottom Then
'            .NewPage
'         End If
'      Else
'         If .currentY + (3 * Const_HighFont) > .PageHeight - .MarginBottom Then
'            .NewPage
'         End If
'      End If
      Call .AddTable_MAdj(CONST_FORMAT_DETAIL, sDetail, mCol, "0|0|0|0.9|0|0|0|0.7|0|0|0|0|0")
'     Call .AddTable(CONST_FORMAT_DETAIL, "", sDetail, mCol, , , , , , True)
'     Const_HighFont = .currentY - CurY
      Total_Sum_Labour = Total_Sum_Labour + CLng(mReport.SUM_LABOUR)
      Total_Sum_Part = Total_Sum_Part + CLng(mReport.SUM_PART)
      Total_Sum_Petrol = Total_Sum_Petrol + CLng(mReport.SUM_PETROL)
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub
Private Sub PrintTotal()
On Error GoTo ErrHandle

Dim sTotal As String
Dim sTotalAll As String
Dim StartCurXDrawLine As Long
Dim EndCurXDrawLine As Long
Dim const_format As String
'^609|^1270|^2285|^1270|^1270|^609|^1016|^1016|^1168|^1016|^1016|^1016|^1777.35099337748;
   StartCurXDrawLine = mVSP.MarginLeft + 609 + 1270 + 2285 + 1270 + 1270 + 609 + 1016 + 1016 + 1168
   EndCurXDrawLine = mVSP.MarginLeft + 609 + 1270 + 2285 + 1270 + 1270 + 609 + 1016 + 1016 + 1168 + 1016 + 1016 + 1016
   Total_All = Total_Sum_Labour + Total_Sum_Part + Total_Sum_Petrol
   sTotal = "||||||||รวม|" & Format_Number(str(Total_Sum_Petrol)) & "|" & Format_Number(str(Total_Sum_Part)) & "|" & Format_Number(str(Total_Sum_Labour)) & "|"
   sTotalAll = "||||||||รวมทั้งหมด|||" & Format_Number(str(Total_All)) & "|"
   const_format = "^12|^25|<45|<25|<25|<12|^20|^20|<23|>20|>20|>20|<35" & VSP_NEW_LINE
   With mVSP
      .FontBold = True
      .FontSize = 12
      .TableBorder = tbNone
      Call .DrawLine(StartCurXDrawLine, .currentY, EndCurXDrawLine, .currentY)
      Call .AddTable(const_format, "", sTotal, mCol, , , , , , True)
      Call .DrawLine(StartCurXDrawLine, .currentY, EndCurXDrawLine, .currentY)
      Call .AddTable(const_format, "", sTotalAll, mCol, , , , , , True)
      StartCurXDrawLine = StartCurXDrawLine + 1016 + 1016
      Call .DrawLine(StartCurXDrawLine, .currentY, EndCurXDrawLine, .currentY)
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub
Private Sub PrintFooter()
On Error GoTo ErrHandle

Dim sCaption1 As String
Dim sCaption2 As String
Dim sCaption3 As String
Dim CurX As Long
Dim curY As Long
Dim StartX As Long
Dim startY As Long

   sCaption1 = "รหัสรายงาน: " & SCREEN_ID
   sCaption2 = "กรมทางหลวง"
   sCaption3 = "ผู้พิมพ์: " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   With mVSP
'*************************************************
      curY = .currentY  'เก็บค่า y
      CurX = .currentX  'เก็บค่า x
'*************************************************
      startY = .PageHeight - .MarginBottom
      StartX = .MarginLeft
      .currentY = startY
      .currentX = StartX
      .FontSize = 12
      .FontBold = False
      Call .DrawLine(StartX, startY, .PageWidth - .MarginRight, startY)
      .TextAlign = taLeftBottom
      .Text = sCaption1
      .TextAlign = taCenterBottom
      .Text = sCaption2
      .TextAlign = taRightBottom
      .Text = sCaption3
'*************************************************
      .currentY = curY  'คืนค่า y
      .currentX = CurX  'คืนค่า x
'*************************************************
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintFooter")
   err.Raise gErrhandler.LastErrNo, "PrintFooter", gErrhandler.LastErrMsg
End Sub



