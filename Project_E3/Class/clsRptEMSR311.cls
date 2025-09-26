VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR311"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR311"
Private Const SCREEN_ID As String = "EMSR311"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private Const_HighFont As Long

Private Sum_T_Petrol As Long
Private Sum_T_Part As Long
Private Sum_T_Labour As Long
Private Sum_All As Long

Private Const CONST_FORMAT_TABLE = "^20|^75|^45|^20|^40|^40|^40|^40" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "^20|<75|^45|>20|^40|>40|>40|>40" & VSP_NEW_LINE

Private Type EMSR311
   ROW_COUNT As String
   EQ_TYPE_NAME As String
   DOH_NO As String
   T_COUNT As String
   T_PETROL As String
   T_PART As String
   T_LABOUR As String
   T_PRIVATE As String
End Type

Private mReport As EMSR311
Private mBudgetEquipTypeDesc As String

Private Const CONST_COL_COUNT = 8
Private Const CONST_ROW_COUNT = 0            'จำนวน Record   Number(5)
Private Const CONST_EQ_TYPE_NAME = 1         '[n]   ประเภทเครื่องจักร VarChar2(50)
Private Const CONST_DOH_NO = 2               '[n]   หมายเลขเครื่องจักร   VarChar2(14)
Private Const CONST_T_COUNT = 3              '[n]   จำนวนครั้ง  Number(9)
Private Const CONST_T_PETROL = 4             '[n]   ค่าน้ำมันหล่อลื่น Number(16,2)
Private Const CONST_T_PART = 5               '[n]   ค่าอะไหล่และวัสดุ Number(16,2)
Private Const CONST_T_LABOUR = 6             '[n]   แรงงาน   Number(16,2)
Private Const CONST_T_PRIVATE = 7            '[n]   ค่าจ้างบริการ  Number(16,2)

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
Dim in_FROM_ORG_ID As String
Dim in_TO_ORG_ID As String
Dim in_FROM_EQ_TYPE_CODE As String
Dim in_TO_EQ_TYPE_CODE As String
Dim in_ORG_ID   As String                 'หน่วยงานผู้สร้างเอกสาร  Number(9)
Dim in_BUDGET_EQUIP_TYPE  As String
Dim in_EQ_TYPE_CODE   As String           'รหัสประเภทเครื่องจักร   Char(2)
Dim in_START_CLOSE_DATE  As String        'ตั้งแต่วันที่ปิดงาน  Date
Dim in_END_CLOSE_DATE As String           'จนถึงวันที่ปิดงาน Date

Dim out_row_count   As String             'จำนวน Record   Number(5)
Dim out_EQ_TYPE_NAME As String            '[n]   ประเภทเครื่องจักร VarChar2(50)
Dim out_doh_no As String                  '[n]   หมายเลขเครื่องจักร   VarChar2(14)
Dim out_T_COUNT As String                 '[n]  จำนวนครั้ง  Number(9)
Dim out_T_PETROL As String                '[n] ค่าน้ำมันหล่อลื่น Number(16,2)
Dim out_T_PART As String                  '[n]   ค่าอะไหล่และวัสดุ Number(16,2)
Dim out_T_LABOUR As String                '[n] แรงงาน   Number(16,2)
Dim out_T_PRIVATE As String               '[n]   ค่าจ้างบริการ  Number(16,2)

Dim lng_EQ_TYPE_NAME As Long
Dim lng_doh_no As Long
Dim lng_T_COUNT As Long
Dim lng_T_PETROL As Long
Dim lng_T_PART As Long
Dim lng_T_LABOUR As Long
Dim lng_T_PRIVATE As Long

   lng_EQ_TYPE_NAME = 1
   lng_doh_no = 1
   lng_T_COUNT = 1
   lng_T_PETROL = 1
   lng_T_PART = 1
   lng_T_LABOUR = 1
   lng_T_PRIVATE = 1

   Preview_Report = False
   in_FROM_ORG_ID = mPara("FROM_ORG_ID")
   in_TO_ORG_ID = mPara("TO_ORG_ID")
   in_FROM_EQ_TYPE_CODE = mPara("FROM_EQ_TYPE_CODE")
   in_TO_EQ_TYPE_CODE = mPara("TO_EQ_TYPE_CODE")

   in_BUDGET_EQUIP_TYPE = Trim$(mPara("BUDGET_EQUIP_TYPE"))
      in_START_CLOSE_DATE = DateDMY2YMD(Trim$(mPara("START_CLOSE_DATE")))
   in_END_CLOSE_DATE = DateDMY2YMD(Trim$(mPara("END_CLOSE_DATE")))
   If Trim$(mPara("EQ_TYPE_CODE")) <> "" Then
      in_EQ_TYPE_CODE = Trim$(mPara("EQ_TYPE_CODE"))
   End If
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
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "START_CLOSE_DATE", in_START_CLOSE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "END_CLOSE_DATE", in_END_CLOSE_DATE) Then GoTo BEFORE_EXIT
   If in_EQ_TYPE_CODE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", in_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   End If
   
   ServiceName = "E3_RepEMSR311"
   If Not CallService(gSASc, ServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If Val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
   ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   out_row_count = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   out_EQ_TYPE_NAME = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
   out_doh_no = SASDGetValue(gSASc, rcode, "DOH_NO")
   out_T_COUNT = SASDGetValue(gSASc, rcode, "T_COUNT")
   out_T_PETROL = SASDGetValue(gSASc, rcode, "T_PETROL")
   out_T_PART = SASDGetValue(gSASc, rcode, "T_PART")
   out_T_LABOUR = SASDGetValue(gSASc, rcode, "T_LABOUR")
   out_T_PRIVATE = SASDGetValue(gSASc, rcode, "T_PRIVATE")

   Call SetFormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   ReDim pData(CONST_COL_COUNT - 1)

   For i = 1 To Val(out_row_count)
      pData(CONST_ROW_COUNT) = out_row_count
      pData(CONST_EQ_TYPE_NAME) = Trim$(GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF))
      pData(CONST_DOH_NO) = Format_Machine(Trim$(GetParam(out_doh_no, lng_doh_no, blnEOF)))
      pData(CONST_T_COUNT) = Trim$(GetParam(out_T_COUNT, lng_T_COUNT, blnEOF))
      pData(CONST_T_PETROL) = Format_Number(Trim$(GetParam(out_T_PETROL, lng_T_PETROL, blnEOF)))
      pData(CONST_T_PART) = Format_Number(Trim$(GetParam(out_T_PART, lng_T_PART, blnEOF)))
      pData(CONST_T_LABOUR) = Format_Number(Trim$(GetParam(out_T_LABOUR, lng_T_LABOUR, blnEOF)))
      pData(CONST_T_PRIVATE) = Trim$(GetParam(out_T_PRIVATE, lng_T_PRIVATE, blnEOF))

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
   sCaption1 = "รายงานแสดงจำนวนครั้งที่รับบริการหล่อลื่นของเครื่องจักรกล"
'   sCaption2 = "หน้าที่" & mVSP.CurrentPage
   sCaption3 = "วันที่แล้วเสร็จ " & mPara("START_CLOSE_DATE") & " ถึง " & mPara("END_CLOSE_DATE")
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
   const_format_condition1 = ">1772|<8218" & VSP_NEW_LINE
   
   mVSP.fontSize = 14
   mVSP.fontBold = False
   
   sCaption = "ศูนย์เครื่องจักรกล จาก|" & mPara("ORG_CODE_SCODE") & " : " & mPara("ORG_NAME")
   Call mVSP.AddTable(const_format_condition1, "", sCaption & "|", mCol, , , , , False, True)
   
   sCaption = " ถึง|" & mPara("ORG_CODE_SCODE_TO") & " : " & mPara("ORG_NAME_TO")
   Call mVSP.AddTable(const_format_condition1, "", sCaption & "|", mCol, , , , , False, True)
   
   If mPara("EQ_TYPE_CODE") <> "" And mPara("EQ_TYPE_CODE_TO") <> "" Then
      sCaption2 = "เงื่อนไข: รหัสประเภทเครื่องจักร " & mPara("EQ_TYPE_CODE") & " " & mPara("EQ_TYPE_NAME") & " ถึง " & mPara("EQ_TYPE_CODE_TO") & " " & mPara("EQ_TYPE_NAME_TO")
      Call mVSP.AddTable(const_format_condition, "", sCaption2 & "|", mCol, , , , , , True)
   ElseIf mPara("EQ_TYPE_CODE") <> "" Then
      sCaption2 = "เงื่อนไข: รหัสประเภทเครื่องจักร " & mPara("EQ_TYPE_CODE") & " " & mPara("EQ_TYPE_NAME")
      Call mVSP.AddTable(const_format_condition, "", sCaption2 & "|", mCol, , , , , , True)
   End If
   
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
   mVSP.fontSize = 12
   
   sCaption = "ลำดับที่|ประเภทเครื่องจักรกล|หมายเลข" & vbCrLf & "เครื่องจักรกล|จำนวนครั้ง|ค่าน้ำมันหล่อลื่น|ค่าอะไหล่และ วัสดุ|แรงงาน|รวม"
   Call mVSP.AddTable(CONST_FORMAT_TABLE, "", sCaption, mCol, , , , , False, True)
   
   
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
      mReport.EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
      mReport.DOH_NO = pData(CONST_DOH_NO)
      mReport.T_COUNT = pData(CONST_T_COUNT)
      mReport.T_PETROL = pData(CONST_T_PETROL)
      mReport.T_PART = pData(CONST_T_PART)
      mReport.T_LABOUR = pData(CONST_T_LABOUR)
      mReport.T_PRIVATE = pData(CONST_T_PRIVATE)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub
Private Sub PrintDetail(ByVal index As Long)
On Error GoTo ErrHandle

Dim Sum As Long
Dim sDetail As String
'Dim CurY As Long
Dim StartCurXDrawLine As Long
   Sum = CLng(mReport.T_PART) + CLng(mReport.T_LABOUR) + CLng(mReport.T_PETROL)
   
   sDetail = str(index) & "|" & mReport.EQ_TYPE_NAME & "|" & mReport.DOH_NO & "|" & mReport.T_COUNT
   sDetail = sDetail & "|" & mReport.T_PETROL & "|" & mReport.T_PART & "|" & mReport.T_LABOUR
   sDetail = sDetail & "|" & Format_Number(Sum)
   
   Sum_All = Sum_All + Sum
   Sum_T_Labour = Sum_T_Labour + CLng(mReport.T_LABOUR)
   Sum_T_Part = Sum_T_Part + CLng(mReport.T_PART)
   Sum_T_Petrol = Sum_T_Petrol + CLng(mReport.T_PETROL)
   With mVSP
   .fontSize = 12
   .fontBold = False
   .TableBorder = tbNone
'   CurY = .currentY
   Call .AddTable(CONST_FORMAT_DETAIL, "", sDetail, mCol, , , , , , True)
'   const_highfont = .currentY - CurY
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTotal()
On Error GoTo ErrHandle

Dim StartCurXDrawLine As Long
Dim const_format As String
Dim sTotal As String

'   ^650|<2438|^1463|>650|>1300|>1300|>1300|>1300.5;
   With mVSP
      .fontBold = True
      .fontSize = 12
      .TableBorder = tbNone
      StartCurXDrawLine = .MarginLeft + 650 + 2438 + 1463 + 650
      sTotal = "|||รวม|" & Format_Number(Sum_T_Petrol) & "|" & Format_Number(Sum_T_Part) & "|" & Format_Number(Sum_T_Labour) & "|" & Format_Number(Sum_All)
      Call .DrawLine(StartCurXDrawLine, .currentY, .PageWidth - .MarginRight, .currentY)
      Call .AddTable(CONST_FORMAT_DETAIL, "", sTotal, mCol, , , , , , True)
      Call .DrawLine(StartCurXDrawLine, .currentY, .PageWidth - .MarginRight, .currentY)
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


