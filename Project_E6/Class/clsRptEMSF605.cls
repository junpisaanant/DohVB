VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF605"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements ClsReport
Private Const MODULE_NAME = "clsRptEMSF605"   '"พ. 1-20"
Private Const SCREEN_ID = "EMSF605"
Private Const TITLE_NAME = "กรมทางหลวง"
Private Const TITLE_NAME2 = "ใบเบิกของ"
Private Const C_ORIENTATION = orPortrait

Private Const C_HEAD_FILE_FORMAT As String = "<100" & VSP_NEW_LINE

Private Const COLUMN_FORMAT  As String = "^6|^6|^8|^35|^22|^23" & VSP_NEW_LINE
Private Const COLUMN_FORMAT1  As String = "^6|^6|^~8|^~35|^11|^11|^11|^12" & VSP_NEW_LINE


Private Const CONST_COL_COUNT = 9
Private Const CONST_NO = 0
Private Const CONST_QUANTITY = 1
Private Const CONST_UNIT_NAME = 2
Private Const CONST_PART_CODE = 3
Private Const CONST_PART_NAME = 4
Private Const CONST_QUANTATION_PRICE = 5
Private Const CONST_QUANTATION_MNY = 6
Private Const CONST_PRICE = 7
Private Const CONST_PRICE_MNY = 8

Private F020_NO As String
Private F020_DATE As String
Private FROM_ORG_NAME As String
Private Org_Name As String
Private PART_TYPE As String
Private f104_no As String
Private f128_no As String
Private F126_NO As String
Private TAMBON As String
Private Inform As String
Private PRV_NAME As String
Private PROCURE_REASON As String
Private Org_Level As String
Private TOT_QUANTITY As Double
Private TOT_RECODE As Long


Private mCgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private m_strHdrTables(5) As String
Private m_strFormats(5) As String
Dim RowCount As Long
Dim rcode As Long
Dim pData() As String
Dim mXX As Long
Dim mYY As Double
Dim strprint As String
Dim pCol() As Long
Dim strformat As String
Dim mSumPriceAssign() As Double
Dim mSumPriceReal() As Double
Dim startY As Double
Dim mlastRec As Boolean
Dim startY1 As Double


Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    Call mParam.Add(varItem, strName)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
   
'   Set mcgrdArray = RHS
'   mcgrdArray.Init (CONST_COL_COUNT)
   
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Sub ClearParam()
On Error GoTo ErrHandle
    Dim i As Integer
    For i = 1 To mParam.count
        mParam.Remove 1
    Next i
    Set mParam = Nothing
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub
Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   Set mExcel = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   
'   Set mcgrdArray = New CgrdArray
   
   If Not Operate(Errcode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
'   Call Operate
   Previews = True
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function



Private Sub mVSP_EndPage()
mvsp.DrawLine mvsp.MarginLeft, mvsp.currentY, mvsp.MarginLeft, startY1
mvsp.DrawLine mvsp.MarginLeft, mvsp.currentY, mvsp.MarginLeft + m_LWidth, mvsp.currentY
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   
   With mvsp
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      If mlastRec = False Then
         Call PrintHeader
         startY1 = .currentY
      End If
      ' ======= Default Report Head  ================

  
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub




Private Function GetData(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
   GetData = False


   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "F020_NO", mParam("F020_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", mParam("BUDGET_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   
   
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'###################################  CALL SERVICE  ####################################'

'   rcode = gSASc.CallService("E6_GetF020", pSASD, 360)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_GetF020" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_GetF020", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

'   Output Data
   F020_NO = SASDGetValue(gSASc, rcode, "F020_NO")
   F020_DATE = SASDGetValue(gSASc, rcode, "F020_DATE")
   PART_TYPE = SASDGetValue(gSASc, rcode, "PART_TYPE")
   PROCURE_REASON = SASDGetValue(gSASc, rcode, "PROCURE_REASON")
   f104_no = SASDGetValue(gSASc, rcode, "F104_NO")
   f128_no = SASDGetValue(gSASc, rcode, "F128_NO")
   F126_NO = SASDGetValue(gSASc, rcode, "F126_NO")
   Org_Level = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
   
'   If ORG_LEVEL = gFlagForRepair.Repair Then   '"R" Then
'   FROM_ORG_NAME = SASDGetValue(gSASc, rcode, "FROM_ORG_NAME")
'
'   ElseIf ORG_LEVEL = gFlagForRepair.Private Then '"P" Then
'      ORG_Name = SASDGetValue(gSASc, rcode, "ORG_NAME")
'      FROM_ORG_NAME = SASDGetValue(gSASc, rcode, "FROM_ORG_NAME")
'   End If
   
   If Org_Level = gOrgLevel.Province Then '"P" Then
      Org_Name = SASDGetValue(gSASc, rcode, "ORG_NAME")
      FROM_ORG_NAME = SASDGetValue(gSASc, rcode, "FROM_ORG_NAME")
   Else
       'ORG_LEVEL = gFlagForRepair.Repair   '"R"
      FROM_ORG_NAME = SASDGetValue(gSASc, rcode, "FROM_ORG_NAME")
   End If
   Inform = SASDGetValue(gSASc, rcode, "INFORM")
   TAMBON = SASDGetValue(gSASc, rcode, "TAMBON")
   PRV_NAME = SASDGetValue(gSASc, rcode, "PRV_NAME")
   
   
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   Set mCgrdArray = New CgrdArray
   mCgrdArray.init (CONST_COL_COUNT)
   mCgrdArray.Clear
   
   For i = 0 To RowCount - 1
      pData(CONST_NO) = SASDGetValue_Array(gSASc, rcode, "F020_ORDER_N", i)
      pData(CONST_QUANTITY) = SASDGetValue_Array(gSASc, rcode, "QUANTITY", i)
      pData(CONST_UNIT_NAME) = SASDGetValue_Array(gSASc, rcode, "UNIT_SHORT_NAME", i)
      pData(CONST_PART_CODE) = SASDGetValue_Array(gSASc, rcode, "PART_CODE", i)
      pData(CONST_PART_NAME) = SASDGetValue_Array(gSASc, rcode, "PART_NAME", i)
      pData(CONST_QUANTATION_PRICE) = SASDGetValue_Array(gSASc, rcode, "QUOTATION_PRICE", i)
      pData(CONST_PRICE) = SASDGetValue_Array(gSASc, rcode, "PRICE", i)
      pData(CONST_QUANTATION_MNY) = val(pData(CONST_QUANTITY)) * val(pData(CONST_QUANTATION_PRICE))
      pData(CONST_PRICE_MNY) = val(pData(CONST_QUANTITY)) * val(pData(CONST_PRICE))
      mCgrdArray.Add pData
      
   Next i
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strType As String
Dim strDateconsign As String
Dim strMonthconsign As String
Dim mBufHight As Double
   Operate = False
     With mvsp

      If Not GetData(Errcode) Then GoTo BEFORE_EXIT
      
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 500 'G_MARGINLEFT
      .MarginRight = 500 'G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
   
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      mblnNewPage = False

'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbNone
      
      strformat = "<35|^30|<5|<30" & VSP_NEW_LINE
      strprint = "|" & TITLE_NAME & "||" & "ใบเบิกเลขที่ " & F020_NO & VSP_NEW_LINE
      
      .StartTable
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell("18", tcFontSize, 1, 2)
      .EndTable
      
      strprint = "พ.20" & "|" & TITLE_NAME2 & "||" & "วันที่ " & ThaiShortDate(F020_DATE) & VSP_NEW_LINE
      .StartTable
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell("16", tcFontSize, 1, 2)
      .EndTable
      
      strformat = "<5|<60|<5|~<30" & VSP_NEW_LINE
      
      If Org_Level = gOrgLevel.Province Then  '"P"

         strprint = "จาก" & "|" & FROM_ORG_NAME & "||" & "ประเภทสิ่งของ" & PART_TYPE & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
                  
         strformat = "<5|<60|<35" & VSP_NEW_LINE
         strprint = "|" & "ตำบล  " & TAMBON & "|" & "อ้างถึง  " & f104_no & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      Else
         
         strprint = "จาก" & "|" & FROM_ORG_NAME & "||" & "ประเภทสิ่งของ  " & PART_TYPE & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
         strformat = "<5|<60|<35" & VSP_NEW_LINE
         strprint = "|" & "ตำบล  " & TAMBON & "|" & "อ้างถึง  " & f104_no & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      End If
      
      
      strprint = "|" & "จังหวัด  " & PRV_NAME & "|" & "ใบสั่งซื้อเลขที่  " & f128_no & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)

      strprint = "|" & "|" & "ใบสั่งจ่ายจากคลังเลขที่  " & F126_NO & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      strformat = "<5|<95" & VSP_NEW_LINE
      strprint = "เรียน" & "|" & Inform & "|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
'      strformat = "<5|<95" & VSP_NEW_LINE
      strprint = "|" & "ข้าพเจ้าขอเบิกสิ่งของต่างๆ ตามรายการดังแจ้งข้างล่างนี้ เพื่อใช้ " & PROCURE_REASON & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
      
      
      Call PrintHeader
      startY1 = .currentY
' table 1
      startY = .currentY
      
      strformat = "^!6|>!6|<!~8|<!~35|>!11|>!11|>!11|>!12" & VSP_NEW_LINE
      mlastRec = False
      Call Print_detail
      startY = .currentY
      Call PRINT_SUM_MNY
      mlastRec = True
      Call DrawLineVerticalSpecial(mvsp, pCol, strformat, 1, .currentY, startY)
      
      
      
      

      mBufHight = 5672
      If (.PageHeight - .currentY) - .MarginBottom > mBufHight Then
         Call PrintLastPage
      Else
         .NewPage
         Call PrintLastPage
      End If
      
      .EndDoc
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With

   Operate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintLastPage()
   With mvsp
      ' table2
      mvsp.DrawLine mvsp.MarginLeft, mvsp.currentY, mvsp.MarginLeft + m_LWidth, mvsp.currentY
      mYY = .currentY
      strformat = "<50|<50" & VSP_NEW_LINE
      strprint = "ได้ตรวจสอบในคลังพัสดุของแขวงฯ แล้ว ไม่มีสิ่งของตามรายการ" & "|" & "ได้ตรวจสอบพัสดุของสำนักทางหลวง, แขวงฯ / หน่วยงาน"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      strprint = "ที่เบิกข้างต้น" & "|" & "ในสังกัดแล้ว ไม่มีสิ่งของตามรายการที่เบิกข้างต้น"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      strformat = "^50|^50" & VSP_NEW_LINE
      strprint = "ลงชื่อ ............................................................." & "|" & "ลงชื่อ ............................................................."
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      strprint = "(หัวหน้างานพัสดุแขวงฯ)" & "|" & "(หัวหน้างานพัสดุสน.ทล./ศูนย์)"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      mvsp.DrawLine mvsp.MarginLeft, mvsp.currentY, mvsp.MarginLeft + m_LWidth, mvsp.currentY
      Call DrawLineVerticalSpecial(mvsp, pCol, strformat, 1, .currentY, mYY)
      Call DrawLineVerticalSpecial(mvsp, pCol, strformat, 2, .currentY, mYY)
      Call .DrawLine(.PageWidth - .MarginRight, .currentY, .PageWidth - .MarginRight, mYY)

'table 3
      
      mYY = .currentY
      strformat = "^60|<40" & VSP_NEW_LINE
      strprint = "รหัสบัญชี" & "|" & "สถานที่ส่งของ ..................................................................."
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      Call DrawLineHorizonSpecial(mvsp, pCol, strformat, 1, 1)
      
      strformat = "^!6|^!13|^!8|^!8|^!10|^!6|^9|<40" & VSP_NEW_LINE
      strprint = "งาน" & "|" & "กองเจ้าของ" & "|" & "หมวด" & "|" & "บัญชีย่อย" & "|" & "สน.ทล.,แขวง" & "|" & "ท้องที่" & "|" & "จำนวนเงิน" & "|" & ".........................................................................................."
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      strprint = "|" & "งบประมาณ" & "|" & "รายจ่าย" & "||" & "ฯลฯ" & "|||" & ".........................................................................................."
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      Call DrawLineHorizonSpecial(mvsp, pCol, strformat, 1, 7)
      
      strprint = "|||||||" & ".........................................................................................."
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      Call DrawLineHorizonSpecial(mvsp, pCol, strformat, 1, 8)
      Call DrawLineVerticalSpecial(mvsp, pCol, strformat, 1, .currentY, mYY)
      Call DrawLineVerticalSpecial(mvsp, pCol, strformat, 8, .currentY, mYY)
      Call .DrawLine(.PageWidth - .MarginRight, .currentY, .PageWidth - .MarginRight, mYY)
      
      mYY = .currentY
      strformat = "^11|^!16|^18|^6|<49" & VSP_NEW_LINE
      strprint = "หน่วยงาน" & "|" & "รายการ" & "|" & "ลายเซ็น" & "|" & "วันที่" & "|" & "ยอดคงเหลือประมาณ ............................................................................."
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      Call DrawLineHorizonSpecial(mvsp, pCol, strformat, 1, 4)
      
      strformat = "<11|<34|^6|<49" & VSP_NEW_LINE
      strprint = "|" & "1. ได้รับเมื่อ" & "||" & "หมายเหตุ................................................................................................"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      Call DrawLineHorizonSpecial(mvsp, pCol, strformat, 2, 3)
      
      
      strformat = "^11|<!16|^18|^6|<49" & VSP_NEW_LINE
      strprint = "สำนักงาน" & "|" & "2. ลงบัญชีประจำงวด" & "|||" & "..............................................................................................................."
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      Call DrawLineHorizonSpecial(mvsp, pCol, strformat, 2, 4)
      
      strformat = "^11|<!16|^18|^6|<49" & VSP_NEW_LINE
      strprint = "ทางหลวง" & "|" & "3. อนุมัติ" & "|||" & "..............................................................................................................."
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      Call DrawLineHorizonSpecial(mvsp, pCol, strformat, 1, 4)
      
      strformat = "<11|<34|^6|<49" & VSP_NEW_LINE
      strprint = "|" & "4. ได้รับเมื่อ" & "||" & "..............................................................................................................."
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      Call DrawLineHorizonSpecial(mvsp, pCol, strformat, 2, 3)
      
      strformat = "^11|<!16|^18|^6|<49" & VSP_NEW_LINE
      strprint = "กองเจ้าสังกัด" & "|" & "5. ลงบัญชีประจำงวด" & "|||" & "..............................................................................................................."
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      Call DrawLineHorizonSpecial(mvsp, pCol, strformat, 2, 4)
      
      strformat = "^11|<!16|^18|^6|<49" & VSP_NEW_LINE
      strprint = "|" & "6. อนุมัติ" & "|||" & "..............................................................................................................."
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      Call DrawLineHorizonSpecial(mvsp, pCol, strformat, 1, 4)
      
      
      strformat = "^11|<34|^6|<49" & VSP_NEW_LINE
      strprint = "กองการพัสดุ" & "|" & "7. งานควบคุมมาตราฐานได้รับเมื่อ" & "||" & "ลงชื่อ  ....................................................................................................."
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      Call DrawLineHorizonSpecial(mvsp, pCol, strformat, 2, 3)
      
      strprint = "|" & "8. งานจัดหาได้รับเมื่อ" & "||" & "ตำแหน่ง  ................................................................................................"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      Call DrawLineVerticalSpecial(mvsp, pCol, strformat, 1, .currentY, mYY)
      Call DrawLineVerticalSpecial(mvsp, pCol, strformat, 2, .currentY, mYY)
      Call DrawLineVerticalSpecial(mvsp, pCol, strformat, 3, .currentY, mYY)
      Call DrawLineVerticalSpecial(mvsp, pCol, strformat, 4, .currentY, mYY)
      
      Call DrawLineHorizonSpecial(mvsp, pCol, strformat, 1, 4)
            
      'Call .DrawLine(.PageWidth - .MarginRight, startY, .PageWidth - .MarginRight, .currentY)
      Call .DrawLine(.PageWidth - .MarginRight, .currentY, .PageWidth - .MarginRight, mYY)
      
   
   
   
   End With

End Sub


Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim dblLastY As Double
Dim lpos() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String

   If Not mblnPrintHeader Then Exit Sub

      
      mvsp.FontSize = 12
      mvsp.TableBorder = tbBottom
      mvsp.DrawLine mvsp.MarginLeft, mvsp.currentY + 20, mvsp.MarginLeft + m_LWidth, mvsp.currentY + 20
      dblLastY = mvsp.currentY
      mvsp.TableBorder = tbColumns
      m_strFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos(), VSP_NEW_LINE)
      sTableHead = "ลำดับ|จำนวน|หน่วย|รายการสิ่งของ|ราคาประมาณ|ราคาจริง" & VSP_NEW_LINE
      Call mvsp.AddTable(m_strFormats(1), "", sTableHead, pCol(), , , , , , True)
      mvsp.DrawLine mvsp.MarginLeft + (55 / 100 * m_LWidth), mvsp.currentY, mvsp.MarginLeft + (100 / 100 * m_LWidth), mvsp.currentY
      m_strFormats(2) = VSP_CalTable(COLUMN_FORMAT1, m_LWidth, lpos(), VSP_NEW_LINE)
      sTableHead = "ที่|| ||หน่วยละ|รวม|หน่วยละ|รวม" & VSP_NEW_LINE
      Call mvsp.AddTable(m_strFormats(2), "", sTableHead, pCol(), , , , , , True)
      mvsp.DrawLine mvsp.MarginLeft, dblLastY, mvsp.MarginLeft, mvsp.currentY
      mvsp.DrawLine mvsp.MarginLeft + m_LWidth, dblLastY, mvsp.MarginLeft + m_LWidth, mvsp.currentY
      mvsp.DrawLine mvsp.MarginLeft, mvsp.currentY, mvsp.MarginLeft + m_LWidth, mvsp.currentY
   
   mvsp.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub Draw_line_Col()
On Error GoTo ErrHandle
   
   With mvsp
      Call .DrawLine(.MarginLeft + (6 / 100 * m_LWidth), mYY, .MarginLeft + (6 / 100 * m_LWidth), .currentY)
      Call .DrawLine(.MarginLeft + (13 / 100 * m_LWidth), mYY, .MarginLeft + (13 / 100 * m_LWidth), .currentY)
      Call .DrawLine(.MarginLeft + (23 / 100 * m_LWidth), mYY, .MarginLeft + (23 / 100 * m_LWidth), .currentY)
      Call .DrawLine(.MarginLeft + (60 / 100 * m_LWidth), mYY, .MarginLeft + (60 / 100 * m_LWidth), .currentY)
      Call .DrawLine(.MarginLeft + (70 / 100 * m_LWidth), mYY, .MarginLeft + (70 / 100 * m_LWidth), .currentY)
      Call .DrawLine(.MarginLeft + (80 / 100 * m_LWidth), mYY, .MarginLeft + (80 / 100 * m_LWidth), .currentY)
      Call .DrawLine(.MarginLeft + (90 / 100 * m_LWidth), mYY, .MarginLeft + (90 / 100 * m_LWidth), .currentY)
      Call .DrawLine(.MarginLeft + (100 / 100 * m_LWidth), mYY, .MarginLeft + (100 / 100 * m_LWidth), .currentY)
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Draw_line_Col")
   Err.Raise gErrhandler.LastErrNo, "Draw_line_Col", gErrhandler.LastErrMsg
End Sub

Private Sub Print_detail()
On Error GoTo ErrHandle
Dim i As Long
   ReDim mSumPriceAssign(CONST_QUANTATION_MNY) As Double
   ReDim mSumPriceReal(CONST_PRICE_MNY) As Double
   With mvsp
      mblnNewPage = True
      For i = 1 To mCgrdArray.ItemCount
         strprint = Format(mCgrdArray(i, CONST_NO), "#,##0") & "|" & _
                     Format(mCgrdArray(i, CONST_QUANTITY), "#,##0") & "|" & _
                     mCgrdArray(i, CONST_UNIT_NAME) & "|" & _
                     mCgrdArray(i, CONST_PART_CODE) & "  " & mCgrdArray(i, CONST_PART_NAME) & "|"
         
         If Trim$(mCgrdArray(i, CONST_QUANTATION_PRICE)) = "" Then
            strprint = strprint & mCgrdArray(i, CONST_QUANTATION_PRICE) & "|"
         Else
            strprint = strprint & Format(val(mCgrdArray(i, CONST_QUANTATION_PRICE)), "#,##0.00") & "|"
         End If
         
         If Trim$(mCgrdArray(i, CONST_QUANTATION_MNY)) = "" Or Trim$(mCgrdArray(i, CONST_QUANTATION_MNY)) = "0" Then
            strprint = strprint & "" & "|"
         Else
            strprint = strprint & Format(val(mCgrdArray(i, CONST_QUANTATION_MNY)), "#,##0.00") & "|"
         End If
         
         If Trim$(mCgrdArray(i, CONST_PRICE)) = "" Then
            strprint = strprint & mCgrdArray(i, CONST_PRICE) & "|"
         Else
            strprint = strprint & Format(val(mCgrdArray(i, CONST_PRICE)), "#,##0.00") & "|"
         End If
         
         If Trim$(mCgrdArray(i, CONST_PRICE_MNY)) = "" Or Trim$(mCgrdArray(i, CONST_PRICE_MNY)) = "0" Then
            strprint = strprint & "" & "|"
         Else
            strprint = strprint & Format(val(mCgrdArray(i, CONST_PRICE_MNY)), "#,##0.00") & "|"
         End If
         
               
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
      TOT_QUANTITY = TOT_QUANTITY + Format(mCgrdArray(i, CONST_QUANTITY), "###0")
      mSumPriceAssign(CONST_QUANTATION_MNY) = mSumPriceAssign(CONST_QUANTATION_MNY) + Format(mCgrdArray(i, CONST_QUANTATION_MNY), "###0.00")
      mSumPriceReal(CONST_PRICE_MNY) = mSumPriceReal(CONST_PRICE_MNY) + Format(mCgrdArray(i, CONST_PRICE_MNY), "###0.00")
            
      Next i
      If i < 16 Then
         Do Until i = 16
            Call .AddTable(strformat, "", "|||||||" & VSP_NEW_LINE, pCol)
            i = i + 1
         Loop
      End If
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_detail")
   Err.Raise gErrhandler.LastErrNo, "Print_detail", gErrhandler.LastErrMsg
End Sub


Private Sub PRINT_SUM_MNY()
On Error GoTo ErrHandle
   strprint = ""
   strprint = "|||" & "รวมทั้งสิ้น  " & Format(mCgrdArray.ItemCount, "#,##0") & "  รายการ จำนวน  " & Format(TOT_QUANTITY, "#,##0") & " หน่วย" & "|" & "รวม" & "|" & Format(mSumPriceAssign(CONST_QUANTATION_MNY), "#,##0.00") & "|" & "รวม" & "|" & Format(mSumPriceReal(CONST_PRICE_MNY), "#,##0.00") & VSP_NEW_LINE
  '  test  strprint = "|||" & "รวมทั้งสิ้น  " & 9999 & "  รายการ จำนวน  " & Format(9999999, "#,##0") & " หน่วย" & "|" & "รวม" & "|" & Format(mSumPriceAssign(CONST_QUANTATION_MNY), "#,##0.00") & "|" & "รวม" & "|" & Format(mSumPriceReal(CONST_PRICE_MNY), "#,##0.00") & VSP_NEW_LINE
   Call mvsp.AddTable(strformat, "", strprint, pCol, , , , , False, True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PRINT_SUM_MNY")
   Err.Raise gErrhandler.LastErrNo, "PRINT_SUM_MNY", gErrhandler.LastErrMsg
End Sub
