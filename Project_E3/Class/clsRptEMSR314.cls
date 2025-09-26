VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR314"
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

Private mDohNo As String
Private mEQTypeName As String
Private mEqMakeName As String
Private mEqModelName As String
Private mFuelCon As String
Private mLastTotalMeter As String
Private mBudgetEquipTypeDesc As String
Private mSpId As String

Private Const STATUS_Y = "ใช้งานได้"
Private Const STATUS_N = "ชำรุด"

Private Const CONST_FORMAT_TABLE = "^60|^60|^60|^50|^80|^100" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "^60|>60|^60|>50|>80|<100" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 6
Private Const CONST_OUT_DC = 0
Private Const CONST_OUT_D = 1
Private Const CONST_OUT_METER_STATUS = 2
Private Const CONST_OUT_OIL_AMOUNT = 3
Private Const CONST_OUT_T = 4
Private Const CONST_OUT_CAL = 5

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

   clsReport_Prints = False
   
   If Not Preview_Report(errcode) Then
      GoTo BEFORE_EXIT
   End If
   
   clsReport_Prints = True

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
   Call PrintCondition(Format_Machine(mDohNo), mEQTypeName, mEqMakeName, mEqModelName, mFuelCon, mLastTotalMeter)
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
Dim RowCount As Long
Dim strMeterT As String
Dim strMeterD As String
Dim strSpId As String

Dim in_DOH_ID As String '   Id เครื่องจักร Number(9)
Dim in_YEAR_MONTH As String ' ปีเดือน (พ.ศ.) Char(6)

Dim out_doh_no  As String 'หมายเลขเครื่องจักร   VarChar2(14)
Dim out_EQ_TYPE_NAME   As String 'ประเภทเครื่องจักร VarChar2(50)
Dim out_EQ_MAKE_NAME   As String 'ยี่ห้อ   VarChar2(50)
Dim out_EQ_MODEL_NAME  As String 'รุ่น  VarChar2(50)
Dim out_FULE_CONSUMTION   As String 'ค่ามาตราฐานการใช้น้ำมัน Number(16,2)
Dim out_LAST_TOTAL_METER  As String 'มิเตอร์สะสมยกมา   Number(9)

Dim out_row_count   As String 'จำนวน Record   Number(5)
Dim out_DAY_OF_MONTH As String '[n]   วันที่   Char(2)
Dim out_METER_END_OF_DAY As String '[n] มิเตอร์เลิกงาน Number(9)
Dim out_METER_STATUS As String '[n]  สภาพมิเตอร์ Char(1)
Dim out_OIL_AMOUNT As String '[n] น้ำมันเชื้อเพลิงที่เติม Number(5)
Dim out_FULE_METER  As String 'ระยะทางที่คำนวณจากน้ำมัน   Number(9)
Dim out_TOTAL_METER As String 'มิเตอร์สะสม Number(9)
Dim out_STR_CALCUCATE  As String 'วิธีคำนวณ   VarChar2(50)

Dim strDetail As String

   Preview_Report = True
   in_DOH_ID = Trim$(mPara("DOH_ID"))
   in_YEAR_MONTH = Trim$(mPara("YEAR_MONTH"))
   
   mSpId = ""

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_ID", in_DOH_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH", in_YEAR_MONTH) Then GoTo BEFORE_EXIT
   
   ServiceName = "E3_RepEMSR314"
   If Not CallService(gSASc, ServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'   sData = gSASc.SASDGetValue(rcode, RET_CODE)
'   If val(sData) = RET_DATA_NOT_FOUND Then
'      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
''      GoTo BEFORE_EXIT
'   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'      sData = gSASc.SASDGetValue(rcode, RET_MSG)
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not SASDShow_Return_List(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   RowCount = val(SASDGetValue(gSASc, rcode, "RECORD_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Call SetFormatPage
 
   mDohNo = SASDGetValue(gSASc, rcode, "DOH_NO")
   mEQTypeName = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
   mEqMakeName = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
   mEqModelName = SASDGetValue(gSASc, rcode, "EQ_MODEL_NAME")
   mFuelCon = SASDGetValue(gSASc, rcode, "FULE_CONSUMTION")
   
   strSpId = SASDGetValue(gSASc, rcode, "SP_ID")
   mSpId = strSpId
   strMeterT = SASDGetValue(gSASc, rcode, "LAST_METER_T")
   strMeterD = SASDGetValue(gSASc, rcode, "LAST_METER_D")
   'mLastTotalMeter = SASDGetValue(gSASc, rcode, "LAST_TOTAL_METER")
   mLastTotalMeter = FormatMeter(strMeterT, strMeterD, strSpId)
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc

   For i = 1 To Date_Of_Month

      out_DAY_OF_MONTH = SASDGetValue_Array(gSASc, rcode, "OUT_DC", i)
      out_METER_END_OF_DAY = SASDGetValue_Array(gSASc, rcode, "OUT_D", i)
      out_METER_STATUS = SASDGetValue_Array(gSASc, rcode, "OUT_METER_STATUS", i)
      out_OIL_AMOUNT = SASDGetValue_Array(gSASc, rcode, "OUT_OIL_AMOUNT", i)
      out_TOTAL_METER = SASDGetValue_Array(gSASc, rcode, "OUT_T", i)
      out_STR_CALCUCATE = SASDGetValue_Array(gSASc, rcode, "OUT_CAL", i)

      pData(CONST_OUT_DC) = out_DAY_OF_MONTH
      pData(CONST_OUT_D) = out_METER_END_OF_DAY
      If out_METER_STATUS = "Y" Then
         pData(CONST_OUT_METER_STATUS) = STATUS_Y
      ElseIf out_METER_STATUS = "N" Then
         pData(CONST_OUT_METER_STATUS) = STATUS_N
      Else
         pData(CONST_OUT_METER_STATUS) = ""
      End If
      pData(CONST_OUT_OIL_AMOUNT) = out_OIL_AMOUNT
      pData(CONST_OUT_T) = out_TOTAL_METER
      pData(CONST_OUT_CAL) = out_STR_CALCUCATE

      strDetail = pData(CONST_OUT_DC) & "|" & _
                  pData(CONST_OUT_D) & "|" & _
                  pData(CONST_OUT_METER_STATUS) & "|" & _
                  pData(CONST_OUT_OIL_AMOUNT) & "|" & _
                  pData(CONST_OUT_T) & "|" & _
                  pData(CONST_OUT_CAL)

      Call GetData(pData)
      Call PrintDetail(strDetail)
   Next i
   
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
      .MarginLeft = 500 'G_MARGINLEFT
      .MarginRight = 500 'G_MARGINRIGHT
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
Dim lngMonth As Long

   curY = 720
   CurX = 752

   sMonth = Right$(mPara("YEAR_MONTH"), 2)
   sYear = Left$(mPara("YEAR_MONTH"), 4)
   lngMonth = val(sMonth)


   sMonth = LongMonthTH(lngMonth)
   Date_Of_Month = GetMaxDay(lngMonth, sYear - 543)

   sCaption1 = "รายงานแสดงมิเตอร์สะสมรายเครื่องจักรกล"
'   sCaption2 = "หน้าที่" & mVSP.CurrentPage
   sCaption3 = "ประจำเดือน " & sMonth & " พ.ศ. " & sYear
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

      .TextAlign = taCenterTop
      .fontBold = True
      .fontSize = 16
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
      .fontSize = 16
      .fontBold = True
      .Text = sCaption3
      
      .TextAlign = taRightTop
      .fontSize = 14
      .fontBold = False
      .Text = sCaption4 & vbCrLf
   
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub
Private Sub PrintCondition(ByVal pDohno As String, ByVal pEqtypename As String, ByVal pEqmakename As String, ByVal pEqmodelname As String, ByVal pFuleconsumtion As String, ByVal pLasttotalmeter As String)
On Error GoTo ErrHandle

Dim sCaption2 As String

   sCaption2 = "รหัสเครื่องจักรกล: " & pDohno & ", ประเภท: " & pEqtypename & ", ยี่ห้อ: " & pEqmakename & ", รุ่น: " & pEqmodelname & ", มิเตอร์สะสมยกมา: " & pLasttotalmeter
   With mVSP
      .fontSize = 14
      .fontBold = False
      .TextAlign = taLeftMiddle
      .Text = "ศูนย์เครื่องจักรกล: " & gUser.Org_FullName  'mPara("ORG_NAME")
      .TextAlign = taRightMiddle
      .Text = "ค่ามาตราฐานการใช้น้ำมัน " & pFuleconsumtion & IIf(mSpId = "", " กม.", " " & GetSP_DESC_SH(CLng(mSpId))) & "/ลิตร" & vbCrLf
      .TextAlign = taLeftMiddle
      .Text = sCaption2 & vbCrLf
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
   mVSP.fontSize = 14
   mVSP.fontBold = False
   mVSP.TextAlign = taCenterMiddle
   
   sCaption = "วันที่ปฎิบัติงาน|มิเตอร์เลิกงาน|สภาพมิเตอร์|น้ำมันเชื้อเพลิงที่เติม|มิเตอร์สะสม|วิธีคำนวณ"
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
   
'   mReport.CARD_ID = pData(CONST_CARD_ID)
'   mReport.ENGINEER_ID = pData(CONST_ENGINEER_ID)
'   mReport.FirstName = pData(CONST_FIRSTNAME)
'   mReport.LastName = pData(CONST_LASTNAME)
'   mReport.RECORD_COUNT = pData(CONST_RECORD_COUNT)
'   mReport.SALARY = pData(CONST_SALARY)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub
Private Sub PrintDetail(sDetail As String)
On Error GoTo ErrHandle

Dim curY As Long
    
   With mVSP
   
   If .currentY + (2 * Const_HighFont) > .PageHeight - .MarginBottom Then
      .NewPage
   End If
   .fontSize = 14
   .fontBold = False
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

