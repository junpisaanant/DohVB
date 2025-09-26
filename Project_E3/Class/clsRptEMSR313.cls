VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR313"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR313"
Private Const SCREEN_ID As String = "EMSR313"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private Const_HighFont As Long


Private Const CONST_1_FORMAT_TABLE = " ^8|^23|^19|^19|^15|^16" & VSP_NEW_LINE
Private Const CONST_1_FORMAT_DETAIL = "^8|^23|<19|<19|>15|^16" & VSP_NEW_LINE
Private Const CONST_2_FORMAT_TABLE = " ^10|^35|^25|^25" & VSP_NEW_LINE
Private Const CONST_2_FORMAT_DETAIL = "^10|^35|<25|<25" & VSP_NEW_LINE

Private Type TypeSalary
   RECORD_COUNT  As String       'จำนวน Record   Number(5)
   ENGINEER_ID As String      '[n] Id ของพนักงานช่าง Number(9)
   CARD_ID As String          '[n]  เลขที่บัตรประจำตัวประชาชน  Varchar2(13)
   FIRSTNAME As String        '[n]   ชื่อ  Varchar2(100)
   LASTNAME As String         '[n] สกุล  Varchar2(100)
   SALARY As String           '[n]   จำนวนเงินเดือน Number(16,2)
   START_DATE As String
End Type
Private mReport As TypeSalary
Private mBudgetEquipTypeDesc As String

Private Const CONST_COL_COUNT = 7
Private Const CONST_RECORD_COUNT = 0
Private Const CONST_ENGINEER_ID = 1
Private Const CONST_CARD_ID = 2
Private Const CONST_FIRSTNAME = 3
Private Const CONST_LASTNAME = 4
Private Const CONST_SALARY = 5
Private Const CONST_START_DATE = 6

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
Dim RowCount As Long
Dim aStart() As Long
Dim aString() As String
Dim aEof() As Boolean

Dim out_RECORD_COUNT As String
Dim out_ENGINEER_ID As String
Dim out_CARD_ID As String
Dim out_FIRSTNAME As String
Dim out_LASTNAME As String
Dim out_SALARY As String

Dim in_FROM_ORG_ID As String
Dim in_TO_ORG_ID As String
Dim in_FROM_EQ_TYPE_CODE As String
Dim in_TO_EQ_TYPE_CODE As String
   Preview_Report = False
   
   in_FROM_ORG_ID = mPara("FROM_ORG_ID")
   in_TO_ORG_ID = mPara("TO_ORG_ID")

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_ID", in_FROM_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TO_ORG_ID", in_TO_ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", Trim$(mPara("SERVICE_OPTION"))) Then GoTo BEFORE_EXIT
   If Trim$(mPara("SERVICE_OPTION")) = "2" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", Trim$(mPara("BUDGET_YEAR"))) Then GoTo BEFORE_EXIT
   End If
   ServiceName = "E3_LstSalaryAll"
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
   
   Call SetFormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   
   RowCount = val(SASDGetValue(gSASc, rcode, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean
   
   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i
   
   aString(CONST_CARD_ID) = SASDGetValue(gSASc, rcode, "CARD_ID")
   aString(CONST_ENGINEER_ID) = SASDGetValue(gSASc, rcode, "ENGINEER_ID")
   aString(CONST_FIRSTNAME) = SASDGetValue(gSASc, rcode, "FIRSTNAME")
   aString(CONST_LASTNAME) = SASDGetValue(gSASc, rcode, "LASTNAME")
   aString(CONST_SALARY) = SASDGetValue(gSASc, rcode, "SALARY")
   aString(CONST_START_DATE) = SASDGetValue(gSASc, rcode, "START_DATE")
   
   For i = 0 To RowCount - 1
      pData(CONST_CARD_ID) = FormatMask(GetParam(aString(CONST_CARD_ID), aStart(CONST_CARD_ID), aEof(CONST_CARD_ID)), gConstCardIDMask)
      pData(CONST_ENGINEER_ID) = GetParam(aString(CONST_ENGINEER_ID), aStart(CONST_ENGINEER_ID), aEof(CONST_ENGINEER_ID))
      pData(CONST_FIRSTNAME) = GetParam(aString(CONST_FIRSTNAME), aStart(CONST_FIRSTNAME), aEof(CONST_FIRSTNAME))
      pData(CONST_LASTNAME) = GetParam(aString(CONST_LASTNAME), aStart(CONST_LASTNAME), aEof(CONST_LASTNAME))
      pData(CONST_RECORD_COUNT) = RowCount
      pData(CONST_SALARY) = Format_Number(GetParam(aString(CONST_SALARY), aStart(CONST_SALARY), aEof(CONST_SALARY)))
      pData(CONST_START_DATE) = ThaiDate(GetParam(aString(CONST_START_DATE), aStart(CONST_START_DATE), aEof(CONST_START_DATE)))
      
      Call GetData(pData)
      Call PrintDetail(i)
   Next
   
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
Dim CurX As Long
Dim curY As Long
   curY = 720
   CurX = 752
   
   If mPara("SERVICE_OPTION") = "1" Then
      sCaption1 = "รายงานแสดงข้อมูลพนักงานในศูนย์เครื่องจักรกล"
   ElseIf mPara("SERVICE_OPTION") = "2" Then
      sCaption1 = "รายงานแสดงข้อมูลพนักงานในศูนย์เครื่องจักรกลที่ไม่มีการปรับเงินเดือน ในปีงบประมาณ " & mPara("BUDGET_YEAR")
   End If
   
'   sCaption2 = "หน้าที่" & mVSP.CurrentPage
   sCaption3 = "วันที่พิมพ์: " & Left$(mPara("DATETIME"), 16)
   
   With mVSP
      .FontBold = True
      .FontSize = 16
      .FontName = G_FONTNAMEHEADER
      .TableBorder = tbNone
      .currentX = CurX
      .currentY = curY
'บรรทัดที่1
      .TextAlign = taCenterTop
      .Text = sCaption1
      .TextAlign = taRightTop
      .FontSize = 14
      .FontBold = False
      .Text = "" & vbCrLf
'บรรทัดที่2
      .TextAlign = taLeftTop
      .FontBold = False
      .FontSize = 14
      .Text = mBudgetEquipTypeDesc

      .TextAlign = taRightTop
      .Text = sCaption3 & vbCrLf
   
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
Dim const_format_condition As String
   const_format_condition = "<95|>5" & VSP_NEW_LINE
   sCaption = "ศูนย์เครื่องจักรกล จาก " & mPara("ORG_CODE_SCODE") & " : " & mPara("ORG_NAME") & " ถึง " & mPara("ORG_CODE_SCODE_TO") & " : " & mPara("ORG_NAME_TO")
   mVSP.FontSize = 14
   Call mVSP.AddTable(const_format_condition, "", sCaption & "|" & VSP_NEW_LINE, mCol, , , , , False)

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
   
   mVSP.FontSize = 14
   
    If mPara("SERVICE_OPTION") = "1" Then
      sCaption = "ลำดับที่|เลขที่ประจำตัวประชาชน|ชื่อ|นามสกุล|เงินเดือนปัจจุบัน|วันที่ปรับเงินเดือน"
      Call mVSP.AddTable(CONST_1_FORMAT_TABLE, "", sCaption, mCol, , , , , , True)
    ElseIf mPara("SERVICE_OPTION") = "2" Then
      sCaption = "ลำดับที่|เลขที่ประจำตัวประชาชน|ชื่อ|นามสกุล"
      Call mVSP.AddTable(CONST_2_FORMAT_TABLE, "", sCaption, mCol, , , , , , True)
    End If
   
   
   mVSP.TableBorder = tbNone

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub
Private Sub GetData(pData() As String)
On Error GoTo ErrHandle
   
   mReport.CARD_ID = pData(CONST_CARD_ID)
   mReport.ENGINEER_ID = pData(CONST_ENGINEER_ID)
   mReport.FIRSTNAME = pData(CONST_FIRSTNAME)
   mReport.LASTNAME = pData(CONST_LASTNAME)
   mReport.RECORD_COUNT = pData(CONST_RECORD_COUNT)
   mReport.SALARY = pData(CONST_SALARY)
   mReport.START_DATE = pData(CONST_START_DATE)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub
Private Sub PrintDetail(ByVal index As Long)
On Error GoTo ErrHandle

Dim sDetail As String
Dim curY As Long
   sDetail = str(index + 1) & "|" & mReport.CARD_ID & "|" & mReport.FIRSTNAME & "|" & mReport.LASTNAME
   
   If mPara("SERVICE_OPTION") = "1" Then
      sDetail = sDetail & "|" & mReport.SALARY & "|" & mReport.START_DATE
   End If
    
   With mVSP
   
'   If .currentY + (2 * const_highfont) > .PageHeight - .MarginBottom Then
'      .NewPage
'   End If
   .FontSize = 14
   .FontBold = False
   .TableBorder = tbNone
'   CurY = .currentY
.CancelPrintFile = False
   If mPara("SERVICE_OPTION") = "1" Then
      Call .AddTable(CONST_1_FORMAT_DETAIL, "", sDetail, mCol, , , , , , True)
   ElseIf mPara("SERVICE_OPTION") = "2" Then
      Call .AddTable(CONST_2_FORMAT_DETAIL, "", sDetail, mCol, , , , , , True)
   End If
   
'   const_highfont = .currentY - CurY
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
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



