VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR127"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False


Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR127"
Private Const SCREEN_ID = "EMSR127"
Private Const TITLE_NAME = "รายงานสรุปการใช้งานเครื่องจักรกลรายเดือน"
'Private Const TITLE_NAME2 = "ประจำปีงบประมาณ"
Private Const C_ORIENTATION = orPortrait
Private Const C_HEAD_FILE_FORMAT As String = "<25|^50|>25;"
Private Const C_HEAD_FILE_FORMAT1 As String = "<75|>25;"
Private Const COLUMN_FORMAT  As String = "^7|^20|^20|^15|^20;"
Private Const DETAIL_FORMAT  As String = "^7|^20|>20|>15|>20;"
Private Const DETAIL2_FORMAT As String = "^27|>20|>15|>20;"

Private Const CONST_COL_COUNT = 5
Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_TOTAL_RENT = 2
Private Const CONST_TOTAL_EXPENSE = 3
Private Const CONST_TOTAL_METER = 4


Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private totRentAmt As Double
Private totExpenseAmt As Double
Dim Rowcount As Long
Dim pDataReturn() As String
Dim pData() As String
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
   Dim strMonth As String
   Dim strYear As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   Dim pCol() As Long
   Dim strprint As String
   Dim strFormat As String
   Dim strorg_code As String
   Dim strorg_desc As String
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
      
      strYear = mParam("BUDGET_YEAR")
      strMonth = LongMonthTH(val(mParam("MONTH_OF_DATE")))
      
      ' ======= Default Report Head  ================
      mOverlayY = .currentY
      
      .TableBorder = tbNone
       
      .FontName = G_FONTNAMETOP
      strDate = GetServerUserDate(True)
      
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", mParam("BUDGET_EQUIP_TYPE_DESC") & "|" & TITLE_NAME & "|" & ";", pCol, , , , , , True)
         Call .TableCell(16, tcFontSize, 1, 1, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 3)
         Call .TableCell(True, tcFontBold, 1, 2)
         
      .EndTable
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & "ประจำเดือน" & Space$(1) & strMonth & Space$(3) & "ปีงบประมาณ" & Space$(1) & strYear & "|" & "วันที่พิมพ์ : " & strDate & ";", pCol, , , , , False, True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(16, tcFontSize, 1, 2)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
      strFormat = "<90|<10;"
      If mParam("ORG_ID") <> "" Then
         strorg_code = frmEMSS126.mskOrgid(4).Text
         strorg_desc = frmEMSS126.txtOrg_Desc(4).Text
         If mParam("EQ_TYPE_CODE_FROM") <> "" Then
            strprint = "ศูนย์เครื่องจักรกล " & strorg_code & Space$(1) & strorg_desc & " ,"
         Else
            strprint = "ศูนย์เครื่องจักรกล " & strorg_code & Space$(1) & strorg_desc
         End If
      End If
      If mParam("EQ_TYPE_CODE_FROM") <> "" Then
         strprint = strprint & "รหัสเครื่องจักรกล  " & mParam("EQ_TYPE_CODE_FROM")
         If mParam("EQ_TYPE_CODE_TO") <> mParam("EQ_TYPE_CODE_FROM") Then
            strprint = strprint & " ถึง " & mParam("EQ_TYPE_CODE_TO")
         End If
      End If
      If strprint <> "" Then
         .FontSize = 14
         Call .AddTable(strFormat, "", "เงื่อนไข : " & strprint & "|" & ";", pCol, , , , , False)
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

   If Not mblnPrintHeader Then Exit Sub
   
   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbAll

   sTableHead = "ลำดับที่|หมายเลขรหัสกรม|ค่าเช่ารวม|ค่าซ่อมรวม|มิเตอร์สิ้นเดือน;"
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
Dim rentAmt As String
Dim expenseAmt As String

   GetData = False

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", mParam("SRH_OPTION")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR_TO", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_OF_DATE", mParam("MONTH_OF_DATE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_OF_DATE_TO", mParam("MONTH_OF_DATE")) Then GoTo BEFORE_EXIT
   If mParam("ORG_ID") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", mParam("EQ_TYPE_CODE_FROM")) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", mParam("EQ_TYPE_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", Replace(mParam("ORG_CODE_FR"), "_", "")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_RepEMSR105", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(SASDGetValue(gSaSc, rcode, "ROWS"))
   lngColCount = val(SASDGetValue(gSaSc, rcode, "COLUMNS"))
   If lngRowCount <= 0 Then GoTo BEFORE_EXIT
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)
   mArray.Clear
   mArray.init (CONST_COL_COUNT)
   
   totRentAmt = 0
   totExpenseAmt = 0

      For i = 0 To Rowcount - 1
         
         Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
         'pData(CONST_NO) = i + 1
         If mParam("BUDGET_EQUIP_TYPE") <> "" Then
            pData(CONST_DOH_NO) = Format_Machine(pDataReturn(0), , mParam("BUDGET_EQUIP_TYPE"))     '1
         Else
            If Len(pDataReturn(0)) > 8 Then
               pData(CONST_DOH_NO) = Format_Machine(pDataReturn(0), , "F")
            Else
               pData(CONST_DOH_NO) = Format_Machine(pDataReturn(0), , "B")
            End If
         End If
         
         rentAmt = pDataReturn(1)
         expenseAmt = pDataReturn(2)
         pData(CONST_TOTAL_RENT) = Format(rentAmt, "#,##0.00")   '2
         pData(CONST_TOTAL_EXPENSE) = Format(expenseAmt, "#,##0.00")   '3
         pData(CONST_TOTAL_METER) = Format(pDataReturn(3), "#,##0")  '4
         
         mArray.Add pData()
         
         totRentAmt = totRentAmt + val(rentAmt)
         totExpenseAmt = totExpenseAmt + val(expenseAmt)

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
                     mArray(i, CONST_TOTAL_METER) & ";"
         Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
      Next i
      
      'Summary Record
      .FontBold = True
      .AddExportCol ("|")
      strprint = "รวมทั้งสิ้น|" & _
                     Format(str(totRentAmt), "#,##0.00") & "|" & _
                     Format(str(totExpenseAmt), "#,##0.00") & "|;"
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




