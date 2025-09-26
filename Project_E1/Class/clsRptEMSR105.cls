VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR105"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False


Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR105"
Private Const SCREEN_ID = "EMSR105"
Private Const TITLE_NAME = "รายงานสรุปการใช้งานเครื่องจักรกล"
Private Const TITLE_NAME2 = "ประจำปีงบประมาณ"
Private Const C_ORIENTATION = orPortrait
Private Const C_HEAD_FILE_FORMAT As String = "<25|^50|>25;"
Private Const C_HEAD_FILE_FORMAT1 As String = "<75|>25;"
Private Const COLUMN_FORMAT  As String = "^7|^15|^15|^15|^17|^13|^15;"
Private Const DETAIL_FORMAT  As String = "^7|^15|>15|>15|>17|<13|<15;"
Private Const DETAIL2_FORMAT As String = "^22|>15|>15|>17|<13|<15;"

Private Const CONST_COL_COUNT = 9
Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_TOTAL_RENT = 2
Private Const CONST_TOTAL_EXPENSE = 3
Private Const CONST_TOTAL_METER = 4
Private Const CONST_RECEIPT_DATE = 5
Private Const CONST_RECEIPT_DETAIL = 6
Private Const CONST_TRANS_DATE = 7
Private Const CONST_TRANS_DETAIL = 8

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Dim Rowcount As Long
Dim pDataReturn() As String
Dim pData() As String
Dim flaglastrec As Boolean

Private totRent As Double
Private totExpense As Double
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
   Dim strFormat As String
   Dim strorg_code As String
   Dim strorg_desc As String
   Dim month As String
   Dim monthTo As String
   With mVSP
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
      
      strYear = frmEMSS126.txtBudgetYr(1).Text
      
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
       
      .FontName = G_FONTNAMETOP
      strDate = GetServerUserDate(True)
      
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", gCurrBudgetEquipDesc & "|" & TITLE_NAME & "|" & ";", pCol, , , , , , True)
         Call .TableCell(16, tcFontSize, 1, 1, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 3)
         Call .TableCell(True, tcFontBold, 1, 2)
         
      .EndTable
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME2 & Space$(3) & strYear & "|" & "วันที่พิมพ์ : " & strDate & ";", pCol, , , , , False, True)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(16, tcFontSize, 1, 2)
      .EndTable
      strFormat = "<100|;"
      If mParam("ORG_CODE_FROM") <> "" Then
         strorg_code = frmEMSS126.mskOrgid(2).Text
         strorg_desc = frmEMSS126.txtOrg_Desc(2).Text
         
         strprint = "ศูนย์เครื่องจักรกล  " & strorg_code & Space$(2) & strorg_desc

         strorg_code = frmEMSS126.mskOrgid(1).Text
         strorg_desc = frmEMSS126.txtOrg_Desc(1).Text
         
         If strorg_code <> ClearMskEd(frmEMSS126.mskOrgid(1)) And strorg_code <> frmEMSS126.mskOrgid(2).Text Then
            strprint = strprint & " ถึง " & strorg_code & Space$(2) & strorg_desc
         End If
         
         If mParam("EQ_TYPE_CODE_FROM") <> "" Then
            strprint = strprint & " , "
         End If
      End If
      
      
      If mParam("EQ_TYPE_CODE_FROM") <> "" Then
         strprint = strprint & "  รหัสเครื่องจักรกล  " & mParam("EQ_TYPE_CODE_FROM")
         
         If mParam("EQ_TYPE_CODE_TO") <> mParam("EQ_TYPE_CODE_FROM") Then
            strprint = strprint & " ถึง " & mParam("EQ_TYPE_CODE_TO") & ", "
         End If
      End If
      month = IIf(mParam("MONTH_OF_DATE") = "00", "", mParam("MONTH_OF_DATE"))
      monthTo = IIf(mParam("MONTH_OF_DATE_TO") = "00", "", mParam("MONTH_OF_DATE_TO"))
      
      
      If month <> "" And monthTo <> "" And month <> monthTo Then
         strprint = strprint & "  เดือน  " & mParam("MONTH_OF_DATE_NAME") & " ถึง " & mParam("MONTH_OF_DATE_TO_NAME") & ", "
      ElseIf monthTo <> "" Then
         strprint = strprint & "  เดือน  " & mParam("MONTH_OF_DATE_NAME") & ", "
      End If
      
      strprint = strprint & "  อายุการใช้งาน  " & mParam("SRH_OPTION_NAME")
      
      If strprint <> "" Then
         .FontSize = 14
         Call .AddTable_MAdj(strFormat, "เงื่อนไข : " & strprint & "|;", pCol, "0.95")
      End If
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

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim strTmp As String
Dim month As String
Dim monthTo As String
   If Not mblnPrintHeader Then Exit Sub
   
   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   monthTo = IIf(mParam("MONTH_OF_DATE_TO") = "00", "", mParam("MONTH_OF_DATE_TO"))
   month = IIf(mParam("MONTH_OF_DATE") = "00", "", mParam("MONTH_OF_DATE"))
   If monthTo <> "" Then
      strTmp = "มิเตอร์สิ้นเดือน" & LongMonthTH(val(mParam("MONTH_OF_DATE_TO")))
   ElseIf month <> "" Then
      strTmp = "มิเตอร์สิ้นเดือน" & LongMonthTH(val(mParam("MONTH_OF_DATE")))
   Else
      strTmp = "มิเตอร์สิ้นปี"
   End If
   
   sTableHead = "ลำดับที่|หมายเลขรหัสกรม|ค่าเช่ารวม|ค่าซ่อมรวม|" & strTmp & "|รับมา|โอน/จำหน่าย;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   
   mVSP.TableBorder = tbNone
   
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
Dim i As Long
Dim month As String
Dim rentAmt As String
Dim expenseAmt As String

   GetData = False

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT

   If mParam("EQ_TYPE_CODE_FROM") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", mParam("EQ_TYPE_CODE_FROM")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", mParam("EQ_TYPE_CODE_FROM")) Then GoTo BEFORE_EXIT
   End If
   If mParam("EQ_TYPE_CODE_TO") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", mParam("EQ_TYPE_CODE_TO")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", mParam("EQ_TYPE_CODE_TO")) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("MONTH_OF_DATE") <> "" Then
      month = IIf(mParam("MONTH_OF_DATE") = "00", "", mParam("MONTH_OF_DATE"))
      If Not SASDAddVar(gSaSc, pSASD, "MONTH_OF_DATE", month) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "MONTH_OF_DATE", "") Then GoTo BEFORE_EXIT
   End If
   
   If mParam("MONTH_OF_DATE_TO") <> "" Then
      month = IIf(mParam("MONTH_OF_DATE_TO") = "00", "", mParam("MONTH_OF_DATE_TO"))
      If Not SASDAddVar(gSaSc, pSASD, "MONTH_OF_DATE_TO", month) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "MONTH_OF_DATE_TO", "") Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", mParam("SRH_OPTION")) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", mParam("ORG_CODE_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", mParam("ORG_CODE_TO")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_RepEMSR105", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSaSc, rcode, ErrCode) Then
      If ErrCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   lngRowCount = val(SASDGetValue(gSaSc, rcode, "ROWS"))
   lngColCount = val(SASDGetValue(gSaSc, rcode, "COLUMNS"))
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)
   mArray.Clear
   mArray.init (CONST_COL_COUNT)
   
   totRent = 0
   totExpense = 0
      For i = 0 To Rowcount - 1
         
         Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
         'pData(CONST_NO) = i + 1
         
         pData(CONST_DOH_NO) = Format_Machine(pDataReturn(0))   '1
         
         rentAmt = pDataReturn(1)
         pData(CONST_TOTAL_RENT) = Format(rentAmt, "#,##0.00")   '2
         
         expenseAmt = pDataReturn(2)
         pData(CONST_TOTAL_EXPENSE) = Format(expenseAmt, "#,##0.00")   '3
         pData(CONST_TOTAL_METER) = Format(pDataReturn(3), "#,##0")  '4
         pData(CONST_RECEIPT_DATE) = ThaiDate(pDataReturn(4), False)
         pData(CONST_RECEIPT_DETAIL) = pDataReturn(5)
         pData(CONST_TRANS_DATE) = ThaiDate(pDataReturn(6), False)
         pData(CONST_TRANS_DETAIL) = pDataReturn(7)
         
         mArray.Add pData()
         
         totRent = totRent + val(rentAmt)
         totExpense = totExpense + val(expenseAmt)
         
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
      
      
      With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      flaglastrec = False
      .StartDoc
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll

      ' Details Redord
      For i = 1 To mArray.ItemCount
            strprint = Format(i, "#,##0") & "|" & _
                        mArray(i, CONST_DOH_NO) & "|" & _
                        mArray(i, CONST_TOTAL_RENT) & "|" & _
                        mArray(i, CONST_TOTAL_EXPENSE) & "|" & _
                        mArray(i, CONST_TOTAL_METER) & "|" & _
                        mArray(i, CONST_RECEIPT_DETAIL) & vbNewLine & mArray(i, CONST_RECEIPT_DATE) & "|" & _
                        mArray(i, CONST_TRANS_DETAIL) & vbNewLine & mArray(i, CONST_TRANS_DATE) & ";"
            Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
      Next i
      
      'Summary Record
      .FontBold = True
      .AddExportCol ("|")
      strprint = "รวมทั้งสิ้น|" & _
                       Format(str(totRent), "#,##0.00") & "|" & _
                       Format(str(totExpense), "#,##0.00") & "|||;"
      Call .AddTable(DETAIL2_FORMAT, "", strprint, pCol(), , , , , , True)
            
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
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.org_code & "-" & gUser.org_subcode & ")"
   mVSP.currentX = XX
   mVSP.currentY = yy
   mVSP.FontSize = strfontsize
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub


