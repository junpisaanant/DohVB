VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR316"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR316"
Private Const SCREEN_ID As String = "EMSR316"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private Const_HighFont As Long
Private sCode As String
Private sName As String
Private sCodeAndName As String
Private sTempCodeAndName As String

Private Sum_All As Double
Private Sum_Org As Double

Private Type EMSR311
   ROW_COUNT As String
   Org_Code As String
   ORG_NAME As String
   PETROL_GRADE_CODE  As String
   REMAIN_QUANTITY  As String
   UNIT_SHORT_NAME  As String
   UNIT_PRICE  As String
   TOTAL_PRICE  As String
End Type

Private mReport As EMSR311
Private mBudgetEquipTypeDesc As String

Private Const CONST_COL_COUNT = 8
Private Const CONST_ROW_COUNT = 0            'จำนวน Record   Number(5)
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_NAME = 2
Private Const CONST_PETROL_GRADE_CODE = 3
Private Const CONST_REMAIN_QUANTITY = 4
Private Const CONST_UNIT_SHORT_NAME = 5
Private Const CONST_UNIT_PRICE = 6
Private Const CONST_TOTAL_PRICE = 7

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
Dim serviceName As String
Dim blnEOF As Boolean
Dim i As Long

Dim sTempOrgCode As String
Dim sTempOrgName As String

Dim in_BUDGET_YEAR As String
Dim in_BUDGET_MONTH As String
Dim in_FROM_ORG_ID As String
Dim in_BUDGET_EQUIP_TYPE As String
Dim in_TO_ORG_ID As String

Dim sFormatDetail As String
Dim sTotal As String

Dim sRowCount As String
Dim out_Org_Code  As String
Dim out_ORG_NAME  As String
Dim out_PETROL_GRADE_CODE  As String
Dim out_REMAIN_QUANTITY  As String
Dim out_UNIT_SHORT_NAME  As String
Dim out_UNIT_PRICE  As String
Dim out_TOTAL_PRICE  As String

Dim lng_Org_Code  As Long
Dim lng_ORG_NAME  As Long
Dim lng_PETROL_GRADE_CODE  As Long
Dim lng_REMAIN_QUANTITY  As Long
Dim lng_UNIT_SHORT_NAME  As Long
Dim lng_UNIT_PRICE  As Long
Dim lng_TOTAL_PRICE  As Long


   lng_Org_Code = 1
   lng_ORG_NAME = 1
   lng_PETROL_GRADE_CODE = 1
   lng_REMAIN_QUANTITY = 1
   lng_UNIT_SHORT_NAME = 1
   lng_UNIT_PRICE = 1
   lng_TOTAL_PRICE = 1

   Preview_Report = False
   
   in_BUDGET_YEAR = mPara("BUDGET_YEAR")
   in_BUDGET_MONTH = mPara("BUDGET_MONTH")
   in_FROM_ORG_ID = mPara("FROM_ORG_ID")
   in_BUDGET_EQUIP_TYPE = mPara("BUDGET_EQUIP_TYPE")
   in_TO_ORG_ID = mPara("TO_ORG_ID")

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_MONTH", in_BUDGET_MONTH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_ID", in_FROM_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TO_ORG_ID", in_TO_ORG_ID) Then GoTo BEFORE_EXIT
   
   serviceName = "E3_RepEMSR316"
   If Not CallService(gSASc, serviceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sRowCount = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   sTempOrgCode = ""
   sTempOrgName = ""
   out_Org_Code = SASDGetValue(gSASc, rcode, "ORG_CODE")
   out_ORG_NAME = SASDGetValue(gSASc, rcode, "ORG_NAME")
   out_PETROL_GRADE_CODE = SASDGetValue(gSASc, rcode, "PETROL_GRADE_CODE")
   out_REMAIN_QUANTITY = SASDGetValue(gSASc, rcode, "REMAIN_QUANTITY")
   out_UNIT_SHORT_NAME = SASDGetValue(gSASc, rcode, "UNIT_SHORT_NAME")
   out_UNIT_PRICE = SASDGetValue(gSASc, rcode, "UNIT_PRICE")
   out_TOTAL_PRICE = SASDGetValue(gSASc, rcode, "TOTAL_PRICE")
   
   sTempOrgCode = Trim$(GetParam(out_Org_Code, 1, blnEOF))
   sCode = Trim$(GetParam(out_Org_Code, 1, blnEOF))
   sName = Trim$(GetParam(out_ORG_NAME, 1, blnEOF))
   sCodeAndName = sCode & space(1) & sName & "|"
   
   Call SetFormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   ReDim pData(CONST_COL_COUNT - 1)
   Sum_All = 0
   For i = 1 To val(sRowCount)
      pData(CONST_ROW_COUNT) = i
      pData(CONST_ORG_CODE) = Trim$(GetParam(out_Org_Code, lng_Org_Code, blnEOF))
      pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(CONST_PETROL_GRADE_CODE) = Trim$(GetParam(out_PETROL_GRADE_CODE, lng_PETROL_GRADE_CODE, blnEOF))
      pData(CONST_REMAIN_QUANTITY) = Trim$(GetParam(out_REMAIN_QUANTITY, lng_REMAIN_QUANTITY, blnEOF))
      pData(CONST_UNIT_SHORT_NAME) = Trim$(GetParam(out_UNIT_SHORT_NAME, lng_UNIT_SHORT_NAME, blnEOF))
      pData(CONST_UNIT_PRICE) = Trim$(GetParam(out_UNIT_PRICE, lng_UNIT_PRICE, blnEOF))
      pData(CONST_TOTAL_PRICE) = Trim$(GetParam(out_TOTAL_PRICE, lng_TOTAL_PRICE, blnEOF))

      sCode = pData(CONST_ORG_CODE)
      sName = pData(CONST_ORG_NAME)
      sCodeAndName = "[" & sCode & "]" & space(1) & sName & "|"
      
      If sTempOrgCode <> sCode Then
         sFormatDetail = "^8|<25|^15|<12|>15|>15" & VSP_NEW_LINE
         sTotal = "|||||" & VSP_NEW_LINE
         
         mVSP.CancelPrintFile = True
         Call mVSP.AddTable(sFormatDetail, "", sTotal, mCol, , , , , , True)
         mVSP.CancelPrintFile = False
         
         Call PrintTotalORG
         Sum_Org = 0
         mVSP.NewPage
      End If
      Call GetData(pData)
      Call PrintDetail(i)
      
      sTempOrgCode = sCode
      sTempOrgName = sName
      sTempCodeAndName = "[" & sTempOrgCode & "]" & space(1) & sTempOrgName & "|"
   Next
   
         sFormatDetail = "^8|<25|^15|<12|>15|>15" & VSP_NEW_LINE
         sTotal = "|||||" & VSP_NEW_LINE
         
         mVSP.CancelPrintFile = True
         Call mVSP.AddTable(sFormatDetail, "", sTotal, mCol, , , , , , True)
         mVSP.CancelPrintFile = False
         
   Call PrintTotalORG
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
      .Orientation = orPortrait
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

Dim sCaption1 As String
Dim sCaption2 As String
Dim sCaption3 As String
Dim sCaption4 As String
Dim CurX As Long
Dim curY As Long

   curY = 720
   CurX = 752
   sCaption1 = "รายงานน้ำมันหล่อลื่นคงเหลือประจำงวด"
'   sCaption2 = "หน้าที่" & mVSP.CurrentPage
   sCaption3 = "ประจำเดือน " & mPara("DIS_MONTH") & " ปี " & mPara("BUDGET_YEAR")
   sCaption4 = "วันที่พิมพ์: " & Left$(mPara("DATETIME"), 16)
   With mVSP
      
      .FontName = G_FONTNAMEHEADER
      .TableBorder = tbNone
      .currentX = CurX
      .currentY = curY
'บรรทัดที่1
      .TextAlign = taLeftTop
      .fontBold = False
      .fontSize = 14
      .Text = ""

      .fontBold = True
      .fontSize = 16
      .TextAlign = taCenterTop
      .Text = sCaption1
      
      .TextAlign = taRightTop
      .fontSize = 14
      .fontBold = False
      .Text = "" & vbCrLf
'บรรทัดที่2
      .TextAlign = taLeftTop
      .fontBold = False
      .fontSize = 14
      .Text = mBudgetEquipTypeDesc
      
      .TextAlign = taCenterTop
      .fontBold = True
      .fontSize = 16
      .Text = sCaption3
      
      .TextAlign = taRightTop
      .fontBold = False
      .fontSize = 14
      .Text = sCaption4 & vbCrLf
   
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub
Private Sub PrintCondition()
On Error GoTo ErrHandle

Dim sCaption As String
Dim sCaption2 As String
Dim const_format_condition As String
Dim const_format_condition1 As String
   const_format_condition = "<80|>20" & VSP_NEW_LINE
   const_format_condition1 = "<95|>5" & VSP_NEW_LINE
   sCaption = "ศูนย์เครื่องจักรกล จาก " & sCode & " : " & sName
   mVSP.fontSize = 14
   mVSP.fontBold = False
   Call mVSP.AddTable(const_format_condition1, "", sCaption & "|", mCol, , , , , , True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCondition")
   err.Raise gErrhandler.LastErrNo, "PrintCondition", gErrhandler.LastErrMsg
End Sub
Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim sCaption As String
Dim sFormatHeader As String
   mVSP.TableBorder = tbAll
   mVSP.fontSize = 12
   sFormatHeader = "^8|^25|^15|^12|^15|^15" & VSP_NEW_LINE
   sCaption = "ลำดับที่|ชนิดน้ำมัน|จำนวนคงเหลือ|หน่วยนับ|ราคาต่อหน่วย|ราคารวม" & VSP_NEW_LINE
   Call mVSP.AddExportCol("ศูนย์เครื่องจักรกล|")
   Call mVSP.AddTable(sFormatHeader, "", sCaption, mCol, , , , , False, True)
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
      mReport.Org_Code = pData(CONST_ORG_CODE)
      mReport.ORG_NAME = pData(CONST_ORG_NAME)
      mReport.PETROL_GRADE_CODE = pData(CONST_PETROL_GRADE_CODE)
      mReport.REMAIN_QUANTITY = pData(CONST_REMAIN_QUANTITY)
      mReport.UNIT_SHORT_NAME = pData(CONST_UNIT_SHORT_NAME)
      mReport.UNIT_PRICE = pData(CONST_UNIT_PRICE)
      mReport.TOTAL_PRICE = pData(CONST_TOTAL_PRICE)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail(ByVal index As Long)
On Error GoTo ErrHandle
Dim sDetail As String
Dim sFormatDetail As String
Dim StartCurXDrawLine As Long

   sDetail = str(index) & "|" & mReport.PETROL_GRADE_CODE
   sDetail = sDetail & "|" & Format_Number(mReport.REMAIN_QUANTITY, 1, True)
   sDetail = sDetail & "|" & mReport.UNIT_SHORT_NAME
   sDetail = sDetail & "|" & Format_Number(mReport.UNIT_PRICE, 2, True)
   sDetail = sDetail & "|" & Format_Number(mReport.TOTAL_PRICE, 2, True) & VSP_NEW_LINE
   
   Sum_Org = Sum_Org + val(mReport.TOTAL_PRICE)
   Sum_All = Sum_All + val(mReport.TOTAL_PRICE)
   sFormatDetail = "^8|<25|>15|<12|>15|>15" & VSP_NEW_LINE
   
   With mVSP
   .fontSize = 12
   .fontBold = False
   .TableBorder = tbNone
   Call .AddExportCol(sCodeAndName)
   Call .AddTable(sFormatDetail, "", sDetail, mCol, , , , , , True)
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub
Private Sub PrintTotal()
On Error GoTo ErrHandle
Dim sFormatDetail As String
Dim StartCurXDrawLine As Long
Dim const_format As String
Dim sTotal As String
Dim y1 As Long
sFormatDetail = "^8|<25|^15|<12|>15|>15" & VSP_NEW_LINE
   With mVSP
      .fontBold = True
      .fontSize = 12
      .TableBorder = tbNone
      sTotal = "||||รวมทั้งหมด|" & Format_Number(Sum_All) & VSP_NEW_LINE
      Call .AddExportCol(" |")
      Call .AddTable(sFormatDetail, "", sTotal, mCol, , , , , , True)
   End With
   
   
   sFormatDetail = ">475|^150|<475" & VSP_NEW_LINE
   sTotal = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(sFormatDetail, "", sTotal, mCol, , , , , , True)

   sTotal = "||" & VSP_NEW_LINE
   Call mVSP.AddTable(sFormatDetail, "", sTotal, mCol, , , , , , True)

   sFormatDetail = ">475|^200|<475" & VSP_NEW_LINE
   sTotal = "ลงชื่อ||หัวหน้าหน่วยหล่อลื่น" & VSP_NEW_LINE
   Call mVSP.AddTable(sFormatDetail, "", sTotal, mCol, , , , , , True)
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 95
   Call DrawLineHorizonSpecial(mVSP, mCol(), sFormatDetail, 2, 2)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   
   sFormatDetail = ">475|^200|<475" & VSP_NEW_LINE
   sTotal = "(||)" & VSP_NEW_LINE
   Call mVSP.AddTable(sFormatDetail, "", sTotal, mCol, , , , , , True)
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 95
   Call DrawLineHorizonSpecial(mVSP, mCol(), sFormatDetail, 2, 2)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub


Private Sub PrintTotalORG()
On Error GoTo ErrHandle
Dim sFormatDetail As String
Dim StartCurXDrawLine As Long
Dim const_format As String
Dim sTotal As String
Dim y1 As Long
sFormatDetail = "^8|<25|^15|<12|>15|>15" & VSP_NEW_LINE
   With mVSP
      .fontBold = True
      .fontSize = 12
      .TableBorder = tbNone
      sTotal = "||||รวม|" & Format_Number(Sum_Org) & VSP_NEW_LINE
      Call .AddExportCol(" |")
      Call .AddTable(sFormatDetail, "", sTotal, mCol, , , , , , True)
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
      .fontSize = 12
      .fontBold = False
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



