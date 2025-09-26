VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR314_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR314"
Private Const SCREEN_ID As String = "EMSR314"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private Const_HighFont As Long
Private Date_Of_Month As Long


Private Const CONST_FORMAT_TABLE = "^50|^60|^60|^70|^90|^80" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "^50|>60|^60|>70|>90|>80" & VSP_NEW_LINE

Private Type TypeSalary
   RECORD_COUNT  As String       'จำนวน Record   Number(5)
   ENGINEER_ID As String      '[n] Id ของพนักงานช่าง Number(9)
   CARD_ID As String          '[n]  เลขที่บัตรประจำตัวประชาชน  Varchar2(13)
   FIRSTNAME As String        '[n]   ชื่อ  Varchar2(100)
   LASTNAME As String         '[n] สกุล  Varchar2(100)
   SALARY As String           '[n]   จำนวนเงินเดือน Number(16,2)
End Type
Private mReport As TypeSalary

Private Const CONST_COL_COUNT = 6
Private Const CONST_RECORD_COUNT = 0
Private Const CONST_ENGINEER_ID = 1
Private Const CONST_CARD_ID = 2
Private Const CONST_FIRSTNAME = 3
Private Const CONST_LASTNAME = 4
Private Const CONST_SALARY = 5


Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mPara = New Collection
   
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

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   Call PrintHeaderReport
   Call PrintCondition("441507913", "รถเก๋ง", "patco", "t200", "10", "4556")
   Call PrintHeaderTable
   Call PrintFooter
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Function Preview_Report(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle

'Dim pSASD As Long
'Dim rcode As Long
'Dim sData As String
'Dim pData() As String
'Dim ServiceName As String
'Dim blnEOF As Boolean
'Dim i As Long
'Dim RowCount As Long
'
'Dim in_DOH_ID As String '   Id เครื่องจักร Number(9)
'Dim in_YEAR_MONTH As String ' ปีเดือน (พ.ศ.) Char(6)
'
'Dim out_DOH_NO  As String 'หมายเลขเครื่องจักร   VarChar2(14)
'Dim out_EQ_TYPE_NAME   As String 'ประเภทเครื่องจักร VarChar2(50)
'Dim out_EQ_MAKE_NAME   As String 'ยี่ห้อ   VarChar2(50)
'Dim out_EQ_MODEL_NAME  As String 'รุ่น  VarChar2(50)
'Dim out_FULE_CONSUMTION   As String 'ค่ามาตราฐานการใช้น้ำมัน Number(16,2)
'Dim out_LAST_TOTAL_METER  As String 'มิเตอร์สะสมยกมา   Number(9)
'
'Dim out_ROW_COUNT   As String 'จำนวน Record   Number(5)
'Dim out_DAY_OF_MONTH As String '[n]   วันที่   Char(2)
'Dim out_METER_END_OF_DAY As String '[n] มิเตอร์เลิกงาน Number(9)
'Dim out_METER_STATUS As String '[n]  สภาพมิเตอร์ Char(1)
'Dim out_OIL_AMOUNT As String '[n] น้ำมันเชื้อเพลิงที่เติม Number(5)
'Dim out_FULE_METER  As String 'ระยะทางที่คำนวณจากน้ำมัน   Number(9)
'Dim out_TOTAL_METER As String 'มิเตอร์สะสม Number(9)
'Dim out_STR_CALCUCATE  As String 'วิธีคำนวณ   VarChar2(50)
'
   Preview_Report = False
'   in_DOH_ID = Trim$(mPara("DOH_ID"))
'   in_YEAR_MONTH = Trim$(mPara("YEAR_MONTH"))
'
'   pSASD = gSASc.SASDAlloc
'   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "DOH_ID", in_DOH_ID) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH", in_YEAR_MONTH) Then GoTo BEFORE_EXIT
'
'   ServiceName = "E3_EMSR314"
'   If Not CallService(gSASc, ServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'   sData = gSASc.SASDGetValue(rcode, RET_CODE)
'   If val(sData) = RET_DATA_NOT_FOUND Then
'      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
'   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'      sData = gSASc.SASDGetValue(rcode, RET_MSG)
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
'
'   out_RECORD_COUNT = SASDGetValue(gSASc, rcode, "RECORD_COUNT")
'   RowCount = val(out_RECORD_COUNT)
'   ReDim pData(CONST_COL_COUNT - 1) As String
'
   Call SetFormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
'
'   For i = 0 To RowCount - 1
'
'      out_CARD_ID = SASDGetValue(gSASc, rcode, "CARD_ID" & "[" & Trim$(str(i)) & "]")
'      out_ENGINEER_ID = SASDGetValue(gSASc, rcode, "ENGINEER_ID" & "[" & Trim$(str(i)) & "]")
'      out_FIRSTNAME = SASDGetValue(gSASc, rcode, "FIRSTNAME" & "[" & Trim$(str(i)) & "]")
'      out_LASTNAME = SASDGetValue(gSASc, rcode, "LASTNAME" & "[" & Trim$(str(i)) & "]")
'      out_SALARY = SASDGetValue(gSASc, rcode, "SALARY" & "[" & Trim$(str(i)) & "]")
'
'      pData(CONST_CARD_ID) = Format(out_CARD_ID, "#-####-#####-##-#")
'      pData(CONST_ENGINEER_ID) = out_ENGINEER_ID
'      pData(CONST_FIRSTNAME) = out_FIRSTNAME
'      pData(CONST_LASTNAME) = out_LASTNAME
'      pData(CONST_RECORD_COUNT) = out_RECORD_COUNT
'      pData(CONST_SALARY) = Format_Number(out_SALARY)
'
'      Call GetData(pData)
'      Call PrintDetail(i)
'   Next
'
   mVSP.EndDoc
   
   Call PrintOverlayPageNo(mVSP)
   
   Preview_Report = True
BEFORE_EXIT:
'   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
'   Call CallSASDFree(gSASc, pSASD, rcode)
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
Dim sMonth As String
Dim sYear As String
   curY = 720
   CurX = 752
'      Case "EMSR314"
'         Set mClsReport = New clsRptEMSR314
'         Call mClsReport.AddParam(Trim$(mskMachine.Text), "DOH_ID")
'         If cboMonth(0).ListIndex <> -1 Then
'            Call mClsReport.AddParam(txtYear(0).Text & Format$(cboMonth(0).ListIndex + 1, "00"), "YEAR_MONTH")
'         End If
'
'         Call mClsReport.AddParam(sDateTime, "DATETIME")
'         Call mClsReport.AddParam(gUser.Org_Code & "-" & gUser.Org_SubCode, "ORG_CODE_SCODE")
'         Call mClsReport.AddParam(gUser.Org_FullName, "ORG_NAME")

   sMonth = Right$(mPara("YEAR_MONTH"), 2)
   sYear = Left$(mPara("YEAR_MONTH"), 4)
   Select Case sMonth
      Case "01"
         sMonth = "มกราคม"
         Date_Of_Month = GetMaxDay(1, sYear)
      Case "02"
         sMonth = "กุมภาพันธ์"
         Date_Of_Month = GetMaxDay(2, sYear)
      Case "03"
         sMonth = "มีนาคม"
         Date_Of_Month = GetMaxDay(3, sYear)
      Case "04"
         sMonth = "เมษายน"
         Date_Of_Month = GetMaxDay(4, sYear)
      Case "05"
         sMonth = "พฤษภาคม"
         Date_Of_Month = GetMaxDay(5, sYear)
      Case "06"
         sMonth = "มิถุนายน"
         Date_Of_Month = GetMaxDay(6, sYear)
      Case "07"
         sMonth = "กรกฏาคม"
         Date_Of_Month = GetMaxDay(7, sYear)
      Case "08"
         sMonth = "สิงหาคม"
         Date_Of_Month = GetMaxDay(8, sYear)
      Case "09"
         sMonth = "กันยายน"
         Date_Of_Month = GetMaxDay(9, sYear)
     Case "10"
         sMonth = "ตุลาคม"
         Date_Of_Month = GetMaxDay(10, sYear)
      Case "11"
         sMonth = "พฤศจิกายน"
         Date_Of_Month = GetMaxDay(11, sYear)
      Case "12"
         sMonth = "ธันวาคม"
         Date_Of_Month = GetMaxDay(12, sYear)
   End Select

   sCaption1 = "รายงานแสดงมิเตอร์สะสมรายเครื่องจักร"
'   sCaption2 = "หน้าที่" & mVSP.CurrentPage
   sCaption3 = "ประจำเดือน " & sMonth & " พ.ศ. " & sYear
   sCaption4 = "วันที่พิมพ์: " & mPara("DATETIME")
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
      .TextAlign = taCenterTop
      .FontSize = 16
      .FontBold = True
      .Text = sCaption3
      
      .TextAlign = taRightTop
      .FontSize = 14
      .FontBold = False
      .Text = sCaption4 & vbCrLf
   
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub
Private Sub PrintCondition(ByVal DohNo As String, ByVal EqTypeName As String, ByVal eqmakename As String, ByVal eqmodelname As String, ByVal fuleconsumtion As String, ByVal lasttotalmeter As String)
On Error GoTo ErrHandle

Dim sCaption1 As String
Dim sCaption2 As String

Dim const_format_condition_1 As String
Dim const_format_condition_2 As String
   const_format_condition_1 = "<50|>50" & VSP_NEW_LINE
   const_format_condition_2 = "<110|<60|<70|<90|<80" & VSP_NEW_LINE
   sCaption1 = "หน่วยงาน: " & mPara("ORG_NAME") & "|ค่ามาตราฐานการใช้น้ำมัน " & fuleconsumtion & " กม./ลิตร"
   sCaption2 = "รหัสเครื่องจักร " & DohNo & "|ประเภท " & EqTypeName & "|ยี่ห้อ " & eqmakename & "|รุ่น " & eqmodelname & "|มิเตอร์สะสมยกมา " & lasttotalmeter
   mVSP.FontSize = 14
   mVSP.FontBold = False
   Call mVSP.AddTable(const_format_condition_1, "", sCaption1, mCol, , , , , , True)
   Call mVSP.AddTable(const_format_condition_2, "", sCaption2, mCol, , , , , , True)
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
   mVSP.FontBold = False
   mVSP.TextAlign = taCenterMiddle
   sCaption = "วันที่ปฎิบัติ งาน|มิเตอร์เลิกงาน|สภาพมิเตอร์|น้ำมันเชื้อเพลิงที่เติม|ระยะทางที่คำนวณจากน้ำมัน|มิเตอร์สะสม"
   Call mVSP.AddTable(CONST_FORMAT_TABLE, "", sCaption, mCol, , , , , , True)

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
   sDetail = sDetail & "|" & mReport.SALARY
    
   With mVSP
   
   If .currentY + (2 * Const_HighFont) > .PageHeight - .MarginBottom Then
      .NewPage
   End If
   .FontSize = 14
   .FontBold = False
   .TableBorder = tbNone
   curY = .currentY
   Call .AddTable(CONST_FORMAT_DETAIL, "", sDetail, mCol, , , , , , True)
   Const_HighFont = .currentY - curY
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
   sCaption3 = "ผู้พิมพ์: " & gUser.UserName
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

