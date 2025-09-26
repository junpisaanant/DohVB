VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR106"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR106"
Private Const SCREEN_ID = "EMSR106"
Private Const TITLE_NAME = "รายงานสรุปจำนวนเครื่องจักรกล"
Private Const C_ORIENTATION = orPortrait

Private Const C_HEAD_FILE_FORMAT As String = "<25|^50|>25;"
Private Const C_HEAD_FILE_FORMAT_2 As String = "<30|^40|>30;"
Private Const C_HEAD_FILE_FORMAT1 As String = "<75|>25;"

Private Const COLUMN_FORMAT  As String = "^5|^9|^6|^18|^14|^14|^14|^10|^10;"
Private Const COLUMN_FORMAT1  As String = "^5|^9|^6|<18|^7|^7|^7|^7|^7|^7|^10|^10;"
Private Const DETAIL_FORMAT  As String = "^5|^9|^6|<18|>7|>7|>7|>7|>7|>7|>10|>10;"
Private Const SUMTOTAL_FORMAT As String = ">38|>7|>7|>7|>7|>7|>7|>10|>10;"

Private Const CONST_COL_COUNT = 11
'Private Const CONST_NO = 0
Private Const CONST_MOTOR_ID = 0
Private Const CONST_RENT = 1
Private Const CONST_DETAIL = 2
Private Const CONST_MAINTAIN_TOT = 3
Private Const CONST_CREATE_TOT = 4
Private Const CONST_OTHER_TOT = 5
Private Const CONST_UNIT_TOT = 6
Private Const CONST_MAINTAIN_TOT_DISP = 7
Private Const CONST_CREATE_TOT_DISP = 8
Private Const CONST_OTHER_TOT_DISP = 9
Private Const CONST_UNIT_TOT_DISP = 10
Private mRepCondition As String
Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Dim pData() As String
Dim Tot_Sum() As Double
Dim mStartYHeader As Double
Private m_PWidth As Long
Private m_LWidth As Long
Dim flaglastrec As Boolean

Private mOverlayY As Double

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
   Set mArray = Nothing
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
'Set mcgrdArray = RHS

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

Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(ErrCode As Long) As Boolean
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
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   If Not Operate(ErrCode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

      If mVSP.SaveFile Then
        If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
      
      If flaglastrec = True Then mVSP.CancelPrintFile = False
      
      Call PrintFooter
      
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strYear As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   Dim pCol() As Long
   Dim strprint As String
   Dim mstrBuget_type As String
   With mVSP
      
      'TextAlign = mVSP.TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If

      
      mOverlayY = .currentY
      
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      
       
      .FontName = G_FONTNAMETOP
      strDate = GetServerUserDate(True)
      
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", gCurrBudgetEquipDesc & "|" & TITLE_NAME & "|" & ";", pCol, , , , , , True)
         Call .TableCell(16, tcFontSize, 1, 1, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      

         strprint = "||" & "วันที่พิมพ์ : " & strDate & ";"
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT_2, "", strprint, pCol(), , , , , False, True)
         Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
      
      Call .AddTable_MAdj("<100|;", mRepCondition & "|;", pCol, "")
      
      Call PrintHeader
      
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If .CancelPrintFile Then .CancelPrintFile = False
         End If
      End If
   
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings

Dim sFormats(5) As String
Dim sTableHead As String
Dim lpos() As Long
Dim pCol() As Long
Dim dblLastY As Double
Dim y2 As Double

Dim i As Long
   
   If Not mblnPrintHeader Then Exit Sub
   
   With mVSP
      strFontName = .FontName
      intFSize = .FontSize
      blnFBold = .FontBold
      blnFUnderLine = .FontUnderline
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMEHEADER
      .FontSize = 12 'G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      
      dblLastY = .currentY
      
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, 9)
      
      sFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos())
      sTableHead = "ลำดับ|รหัสเครื่อง|กลุ่ม|รายละเอียด|บำรุง|ก่อสร้าง|อื่นๆ|จำนวน|จำหน่าย;"
      
      Call .AddTable(sFormats(1), "", sTableHead, pCol(), , , , , False)
      y2 = .currentY
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 5, 7)
      
      sFormats(2) = VSP_CalTable(COLUMN_FORMAT1, m_LWidth, lpos())
      sTableHead = "ที่|จักรกล|ค่าเช่า||ทั้งหมด|จำหน่าย|ทั้งหมด|จำหน่าย|ทั้งหมด|จำหน่าย|(เครื่อง / คัน )|(เครื่อง / คัน );"
      
      Call .AddTable(sFormats(2), "", sTableHead, pCol(), , , , , False)
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, 9)
      For i = 1 To 9
         Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT, i, .currentY, dblLastY)
      Next i
      Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, dblLastY)
      
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 6, mVSP.currentY, y2)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 8, mVSP.currentY, y2)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 10, mVSP.currentY, y2)
      
      .FontName = strFontName
      .FontSize = intFSize
      .FontBold = blnFBold
      .FontUnderline = blnFUnderLine
      .TableBorder = tblBorder
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetData(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim lngRowCount As Long, lngColCount As Long
Dim Rowcount As Long
Dim pDataReturn() As String
Dim i As Long
Dim strprint As String
Dim pCol() As Long

   GetData = False

   pSASD = gSaSc.SASDAlloc
   
   
   mRepCondition = ""
   
   If mParam("EQ_TYPE_CODE_FROM") <> "" Then
      
      mRepCondition = "รหัสเครื่องจักรกล " & mParam("EQ_TYPE_CODE_FROM")
      
      If mParam("EQ_TYPE_CODE_FROM") <> mParam("EQ_TYPE_CODE_TO") And mParam("EQ_TYPE_CODE_TO") <> "" Then
         mRepCondition = mRepCondition & " ถึง " & mParam("EQ_TYPE_CODE_TO")
      End If
      
   End If
   
   If mRepCondition <> "" Then mRepCondition = "เงื่อนไข : " & mRepCondition
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", mParam("EQ_TYPE_CODE_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", mParam("EQ_TYPE_CODE_TO")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_RepEMSR106", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   
   If Not SASDShow_Return_Get(gSaSc, rcode, ErrCode) Then
      If ErrCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If

   
   
   lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   lngColCount = CONST_COL_COUNT 'val(SASDGetValue(gSASc, rcode, COL_COUNT))
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   mArray.Clear
   Call mArray.init(CONST_COL_COUNT)
   
   For i = 0 To Rowcount - 1
      
      Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
'         pData(CONST_NO) = i + 1
      pData(CONST_MOTOR_ID) = pDataReturn(CONST_MOTOR_ID)  '0
      pData(CONST_RENT) = pDataReturn(CONST_RENT)           '1
      pData(CONST_DETAIL) = pDataReturn(CONST_DETAIL)       '2
      pData(CONST_MAINTAIN_TOT) = pDataReturn(CONST_MAINTAIN_TOT)   '3
      pData(CONST_CREATE_TOT) = pDataReturn(CONST_CREATE_TOT)      '4
      pData(CONST_OTHER_TOT) = pDataReturn(CONST_OTHER_TOT)     '5
      pData(CONST_UNIT_TOT) = pDataReturn(CONST_UNIT_TOT)       '6
      pData(CONST_MAINTAIN_TOT_DISP) = pDataReturn(CONST_MAINTAIN_TOT_DISP)
      pData(CONST_CREATE_TOT_DISP) = pDataReturn(CONST_CREATE_TOT_DISP)
      pData(CONST_OTHER_TOT_DISP) = pDataReturn(CONST_OTHER_TOT_DISP)
      pData(CONST_UNIT_TOT_DISP) = pDataReturn(CONST_UNIT_TOT_DISP)
      
      mArray.Add pData()
      
   Next i
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Private Function Operate(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long

     
      Operate = False
      
      If Not GetData(ErrCode) Then Exit Function
      
      ReDim Tot_Sum(CONST_MAINTAIN_TOT To CONST_UNIT_TOT_DISP) As Double

      With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
       m_PWidth = .PageWidth
       m_LWidth = m_PWidth - .MarginLeft - .MarginRight

      .StartDoc
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      flaglastrec = False

      For i = 1 To mArray.ItemCount

         strprint = i & "|" & _
                    mArray(i, CONST_MOTOR_ID) & "|" & _
                    mArray(i, CONST_RENT) & "|" & _
                    mArray(i, CONST_DETAIL) & "|" & _
                    Format_Number(mArray(i, CONST_MAINTAIN_TOT), 0) & "|" & _
                    Format_Number(mArray(i, CONST_MAINTAIN_TOT_DISP), 0) & "|" & _
                    Format_Number(mArray(i, CONST_CREATE_TOT), 0) & "|" & _
                    Format_Number(mArray(i, CONST_CREATE_TOT_DISP), 0) & "|" & _
                    Format_Number(mArray(i, CONST_OTHER_TOT), 0) & "|" & _
                    Format_Number(mArray(i, CONST_OTHER_TOT_DISP), 0) & "|" & _
                    Format_Number(mArray(i, CONST_UNIT_TOT), 0) & "|" & _
                    Format_Number(mArray(i, CONST_UNIT_TOT_DISP), 0) & ";"

         Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True, True)

         Call Sum_Total(i)

      Next i
      
      If mArray.ItemCount > 0 Then
         Call Print_Sum_Total
      End If
      flaglastrec = True
      .TableBorder = tbNone
      .EndDoc
   
   End With
   
   Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)
   
      Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub Sum_Total(Index As Long)
On Error GoTo ErrHandle

   Tot_Sum(CONST_MAINTAIN_TOT) = Tot_Sum(CONST_MAINTAIN_TOT) + CDbl(Format_Number(mArray(Index, CONST_MAINTAIN_TOT), 0, False))
   Tot_Sum(CONST_CREATE_TOT) = Tot_Sum(CONST_CREATE_TOT) + CDbl(Format_Number(mArray(Index, CONST_CREATE_TOT), 0, False))
   Tot_Sum(CONST_OTHER_TOT) = Tot_Sum(CONST_OTHER_TOT) + CDbl(Format_Number(mArray(Index, CONST_OTHER_TOT), 0, False))
   Tot_Sum(CONST_UNIT_TOT) = Tot_Sum(CONST_UNIT_TOT) + CDbl(Format_Number(mArray(Index, CONST_UNIT_TOT), 0, False))
   
   Tot_Sum(CONST_MAINTAIN_TOT_DISP) = Tot_Sum(CONST_MAINTAIN_TOT_DISP) + CDbl(Format_Number(mArray(Index, CONST_MAINTAIN_TOT_DISP), 0, False))
   Tot_Sum(CONST_CREATE_TOT_DISP) = Tot_Sum(CONST_CREATE_TOT_DISP) + CDbl(Format_Number(mArray(Index, CONST_CREATE_TOT_DISP), 0, False))
   Tot_Sum(CONST_OTHER_TOT_DISP) = Tot_Sum(CONST_OTHER_TOT_DISP) + CDbl(Format_Number(mArray(Index, CONST_OTHER_TOT_DISP), 0, False))
   Tot_Sum(CONST_UNIT_TOT_DISP) = Tot_Sum(CONST_UNIT_TOT_DISP) + CDbl(Format_Number(mArray(Index, CONST_UNIT_TOT_DISP), 0, False))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Sum_Total")
   Err.Raise gErrhandler.LastErrNo, "Sum_Total", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String
Dim strfontsize As String

   strfontsize = mVSP.FontSize
   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.FontSize = G_FONTSIZEBOTTOM
   mVSP.FontBold = G_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.currentX = XX
   mVSP.currentY = yy
   mVSP.FontSize = strfontsize
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Sub Print_Sum_Total()
On Error GoTo ErrHandle
Dim strprint As String
Dim pCol() As Long
   
   strprint = "รวม" & "|" & FormatNumber(Tot_Sum(CONST_MAINTAIN_TOT), 0, vbTrue) & "|" & FormatNumber(Tot_Sum(CONST_MAINTAIN_TOT_DISP), 0, vbTrue) & "|" & FormatNumber(Tot_Sum(CONST_CREATE_TOT), 0, vbTrue) & "|" & FormatNumber(Tot_Sum(CONST_CREATE_TOT_DISP), 0, vbTrue) & "|" & FormatNumber(Tot_Sum(CONST_OTHER_TOT), 0, vbTrue) & "|" & FormatNumber(Tot_Sum(CONST_OTHER_TOT_DISP), 0, vbTrue) & "|" & FormatNumber(Tot_Sum(CONST_UNIT_TOT), 0, vbTrue) & "|" & FormatNumber(Tot_Sum(CONST_UNIT_TOT_DISP), 0, vbTrue) & ";"
   Call mVSP.AddTable(SUMTOTAL_FORMAT, "", strprint, pCol(), , , , , , True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Sum_Total")
   Err.Raise gErrhandler.LastErrNo, "Print_Sum_Total", gErrhandler.LastErrMsg
End Sub
