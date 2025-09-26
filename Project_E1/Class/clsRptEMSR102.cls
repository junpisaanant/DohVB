VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR102"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR102"
Private Const SCREEN_ID = "EMSR102"
Private Const TITLE_NAME = "ค่าเสื่อมราคาเครื่องจักรกล ประจำปีงบประมาณ "
Private Const TITLE_NAME2 = "เครื่องจักรกลประเภท"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<25|^50|>25;"
'Private Const DETAIL_FORMAT  As String = ">!4|^!8|^!3|^!6|^!6|>!8.5|>!9.5|>!9|>!10|>!8|>!10|>!9|^!9;"
'Private Const SUMTOTAL_FORMAT As String = "<!27|>!8.5|>!9.5|>!9|>!10|>!8|>!10|>!9|^!9;"
'Private Const COLUMN_FORMAT  As String = "^4|^8|^3|^6|^6|^8.5|^9.5|^9|^10|^8|^10|^9|^9;"
Private Const COLUMN_FORMAT  As String = "^!4|^!8|^!3|^!6|^!5|^!9.5|^!9.5|^!9.5|^!9.5|^!9.5|^!9.5|^!9.5|^!8;"
Private Const DETAIL_FORMAT  As String = "!>4|!^8|!^3|!^6|!^5|!>9.5|!>9.5|!>9.5|!>9.5|!>9.5|!>9.5|!>9.5|!^8;"
Private Const SUMTOTAL_FORMAT As String = "!<26|!>9.5|!>9.5|!>9.5|!>9.5|!>9.5|!>9.5|!>9.5|!^8;"


Private Const CONST_COL_COUNT = 12
'Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 0
Private Const CONST_YEAR = 1
Private Const CONST_ORG_CODE = 2
Private Const CONST_ECO_LIFE_MOF = 3
Private Const CONST_ASSET_FORWARD = 4
Private Const CONST_ASSET_OF_YEAR = 5
Private Const CONST_SUM_ASSET = 6
Private Const CONST_DEPREC_FORWARD = 7
Private Const CONST_DEPREC_VALUE = 8
Private Const CONST_DEPREC_ACCR = 9
Private Const CONST_SUM_DEPREC = 10
Private Const CONST_REF_DATE = 11


Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mSumTotal() As Double
Private OldDoh_no As String
Private mYear As String
Private yy As Long
Dim Row_id As Long
Dim FlagLastrow As Boolean
Dim mStartYHeader As Double
Dim mLastYofPage As Double
Dim flaglastrec As Boolean

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    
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
   
   If Not Operate(True, ErrCode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
      Previews = True
   
   
BEFORE_EXIT:
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function






Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim pCol() As Long
   
   If mVSP.SaveFile Then
     If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If
      
      
   If flaglastrec = True Then mVSP.CancelPrintFile = False
   
   Call PrintFooter
   
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
   Call DrawLineVerticalSpecial(mVSP, pCol, COLUMN_FORMAT, 1, mVSP.currentY, mStartYHeader)
   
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
   Dim strtype As String
   Dim strprint As String
   Dim strDate As String
   Dim pCol() As Long
   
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
      
      If mParam("RENT_COND_CODE") = g_REND_TYPE Then
         strtype = frmEMSS126.optIn.Caption
      ElseIf mParam("RENT_COND_CODE") = g_SUPPORT_TYPE Then
         strtype = frmEMSS126.optOut.Caption
      End If
      
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      .FontName = G_FONTNAMETOP
           
      strprint = gCurrBudgetEquipDesc & "|" & TITLE_NAME & mYear & "|" & "หน้าที่ : " & mVSP.CurrentPage & ";"
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", strprint, pCol(), , , , , , True)
         Call .TableCell(16, tcFontSize, 1, 1, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
      strDate = Left$(GetServerUserDate(True), 16)
      strprint = "|" & TITLE_NAME2 & " : " & strtype & "|" & "วันที่พิมพ์ : " & strDate & ";"
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", strprint, pCol(), , , , , False, True)
         Call .TableCell(16, tcFontSize, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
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
   mVSP.FontSize = 12
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   
   mVSP.TableBorder = tbTop
   mStartYHeader = mVSP.currentY
   
   sTableHead = "ลำดับ|หมายเลข|ปี|หน่วยงาน|อายุการ|ทรัพย์สินยกมา|ทรัพย์สินเพิ่ม/ลด|รวมทรัพย์สิน|ค่าเสื่อมราคายกมา|ค่าเสื่อมราคา|ค่าเสื่อมราคาสะสม|ทรัพย์สินสุทธิ|วันที่;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   sTableHead = "ที่|เครื่องจักรกล|||ใช้งาน|1 ต.ค. " & yy - 1 & "|ระหว่างปี|ณ 30 ก.ย. " & yy & "|1 ต.ค. " & yy - 1 & "|ปี " & mYear & "|ณ 30 ก.ย." & yy & "|ณ 30 ก.ย. " & yy & "|ได้มา/จำหน่าย;"
   mVSP.TableBorder = tbBottom
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   Call DrawLineVerticalSpecial(mVSP, pCol, COLUMN_FORMAT, 1, mVSP.currentY, mStartYHeader)
   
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
Dim Rowcount As Long
Dim lngRowCount As Long, lngColCount As Long
Dim pData() As String, pDataReturn() As String
Dim i As Long
Dim strprint As String
Dim pCol() As Long
Dim sMsgThai As String
   GetData = False
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_COND_CODE", mParam("RENT_COND_CODE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
     
   If mParam("EQ_TYPE_CODE_FROM") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", mParam("EQ_TYPE_CODE_FROM")) Then GoTo BEFORE_EXIT
   End If
   If mParam("EQ_TYPE_CODE_TO") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", mParam("EQ_TYPE_CODE_TO")) Then GoTo BEFORE_EXIT
   End If
   
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_RepEMSR102", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_RepEMSR102" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      Call EndProgram
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_RepEMSR102", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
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
   lngColCount = val(SASDGetValue(gSaSc, rcode, COL_COUNT))
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   mArray.Clear
   With mVSP
      Set mArray = New CgrdArray
      mArray.init (CONST_COL_COUNT)
      mArray.Clear
      For i = 0 To Rowcount - 1
         
         Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
         'pData(CONST_NO) = i + 1
         pData(CONST_DOH_NO) = pDataReturn(CONST_DOH_NO)
         pData(CONST_YEAR) = pDataReturn(CONST_YEAR)
         pData(CONST_ORG_CODE) = Format_Org(pDataReturn(CONST_ORG_CODE))
         pData(CONST_ECO_LIFE_MOF) = pDataReturn(CONST_ECO_LIFE_MOF)
         pData(CONST_ASSET_FORWARD) = pDataReturn(CONST_ASSET_FORWARD)
         pData(CONST_ASSET_OF_YEAR) = pDataReturn(CONST_ASSET_OF_YEAR)
         pData(CONST_SUM_ASSET) = pDataReturn(CONST_SUM_ASSET)
         pData(CONST_DEPREC_FORWARD) = pDataReturn(CONST_DEPREC_FORWARD)
         pData(CONST_DEPREC_VALUE) = pDataReturn(CONST_DEPREC_VALUE)
         pData(CONST_DEPREC_ACCR) = pDataReturn(CONST_DEPREC_ACCR)
         pData(CONST_SUM_DEPREC) = pDataReturn(CONST_SUM_DEPREC)
         pData(CONST_REF_DATE) = pDataReturn(CONST_REF_DATE)
         
         mArray.Add pData()
         
      Next i
      
      OldDoh_no = Left$(mArray(1, CONST_DOH_NO), 2)
      .TableBorder = tbNone
      .EndDoc
   
   End With
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Private Function Operate(blnPreview As Boolean, ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim strprint2 As String
Dim pCol() As Long
Dim pmachine As String
   Operate = False
   ReDim mSumTotal(CONST_ASSET_FORWARD To CONST_SUM_DEPREC) As Double
   
   If Not GetData(ErrCode) Then Exit Function


   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      
      flaglastrec = False
      mYear = mParam("BUDGET_YEAR")
      yy = Right$(mYear, 2)
'===============startdoc===========================
      .StartDoc
      .TableBorder = tbNone
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12
      .FontBold = G_FONTBOLDDETAIL
      For i = 1 To mArray.ItemCount
         
         pmachine = Format_Machine(mArray(i, CONST_DOH_NO))
         If Right$(pmachine, 1) = "-" Then
            pmachine = Left$(pmachine, Len(pmachine) - 1)
         End If
         
         Row_id = Row_id + 1
         If i = 1 Then
            
            strprint = Format(Row_id, "#,##0") & "|" & pmachine & "|"
            strprint = strprint & mArray(i, CONST_YEAR) & "|" & mArray(i, CONST_ORG_CODE) & "|"
            strprint = strprint & mArray(i, CONST_ECO_LIFE_MOF) & "|" & Format(mArray(i, CONST_ASSET_FORWARD), "#,##0.00") & "|"
            strprint = strprint & Format(mArray(i, CONST_ASSET_OF_YEAR), "#,##0.00") & "|"
            strprint = strprint & Format(mArray(i, CONST_SUM_ASSET), "#,##0.00") & "|"
            strprint = strprint & Format(mArray(i, CONST_DEPREC_FORWARD), "#,##0.00") & "|"
            strprint = strprint & Format(mArray(i, CONST_DEPREC_VALUE), "#,##0.00") & "|"
            strprint = strprint & Format(mArray(i, CONST_DEPREC_ACCR), "#,##0.00") & "|"
            strprint = strprint & Format(mArray(i, CONST_SUM_DEPREC), "#,##0.00") & "|"
            strprint = strprint & ThaiShortDate(mArray(i, CONST_REF_DATE)) & ";"
            Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
         Else
            If gCurrBudgetEquipType = "F" Then
               If OldDoh_no <> Left$(mArray(i, CONST_DOH_NO), 2) Then
                  Call Print_Sum_Total
                  Call Clear_mSumTotal
                  .NewPage
                  Row_id = 1
               End If
            End If
            strprint = Format(Row_id, "#,##0") & "|" & pmachine & "|" & _
                       mArray(i, CONST_YEAR) & "|" & mArray(i, CONST_ORG_CODE) & "|" & _
                       mArray(i, CONST_ECO_LIFE_MOF) & "|" & Format(mArray(i, CONST_ASSET_FORWARD), "#,##0.00") & "|" & _
                       Format(mArray(i, CONST_ASSET_OF_YEAR), "#,##0.00") & "|" & Format(mArray(i, CONST_SUM_ASSET), "#,##0.00") & "|" & _
                       Format(mArray(i, CONST_DEPREC_FORWARD), "#,##0.00") & "|" & Format(mArray(i, CONST_DEPREC_VALUE), "#,##0.00") & "|" & _
                       Format(mArray(i, CONST_DEPREC_ACCR), "#,##0.00") & "|" & Format(mArray(i, CONST_SUM_DEPREC), "#,##0.00") & "|" & _
                       ThaiShortDate(mArray(i, CONST_REF_DATE)) & ";"
            Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
            OldDoh_no = Left$(mArray(i, CONST_DOH_NO), 2)
         End If
'new  6/10/2547
         If val(mArray(i, CONST_ASSET_OF_YEAR)) < 0 Then
            strprint2 = ""
            strprint2 = "||||||||" & "-" & Format(mArray(i, CONST_DEPREC_FORWARD), "#,##0.00") & "||"
            strprint2 = strprint2 & "-" & Format(mArray(i, CONST_DEPREC_ACCR), "#,##0.00") & "||;"
            Call .AddTable(DETAIL_FORMAT, "", strprint2, pCol(), , , , , , True)
            .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
            Call Sum_Total(i, False)
            Else
               .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
               Call Sum_Total(i)
            End If
'*/
      Next i
      
      FlagLastrow = True
      If mArray.ItemCount > 0 Then
         Call Print_Sum_Total
      End If
      flaglastrec = True
      .EndDoc
   
   End With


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

Private Sub Sum_Total(Index As Long, Optional flag As Boolean = True)
On Error GoTo ErrHandle

   If flag = True Then
      mSumTotal(CONST_ASSET_FORWARD) = mSumTotal(CONST_ASSET_FORWARD) + Format(mArray(Index, CONST_ASSET_FORWARD), "###0.00")
      mSumTotal(CONST_ASSET_OF_YEAR) = mSumTotal(CONST_ASSET_OF_YEAR) + Format(mArray(Index, CONST_ASSET_OF_YEAR), "###0.00")
      mSumTotal(CONST_SUM_ASSET) = mSumTotal(CONST_SUM_ASSET) + Format(mArray(Index, CONST_SUM_ASSET), "###0.00")
      mSumTotal(CONST_DEPREC_VALUE) = mSumTotal(CONST_DEPREC_VALUE) + Format(mArray(Index, CONST_DEPREC_VALUE), "###0.00")
      mSumTotal(CONST_SUM_DEPREC) = mSumTotal(CONST_SUM_DEPREC) + Format(mArray(Index, CONST_SUM_DEPREC), "###0.00")
      mSumTotal(CONST_DEPREC_FORWARD) = mSumTotal(CONST_DEPREC_FORWARD) + Format(mArray(Index, CONST_DEPREC_FORWARD), "###0.00")
      mSumTotal(CONST_DEPREC_ACCR) = mSumTotal(CONST_DEPREC_ACCR) + Format(mArray(Index, CONST_DEPREC_ACCR), "###0.00")
   Else
      mSumTotal(CONST_ASSET_FORWARD) = mSumTotal(CONST_ASSET_FORWARD) + Format(mArray(Index, CONST_ASSET_FORWARD), "###0.00")
      mSumTotal(CONST_ASSET_OF_YEAR) = mSumTotal(CONST_ASSET_OF_YEAR) + Format(mArray(Index, CONST_ASSET_OF_YEAR), "###0.00")
      mSumTotal(CONST_SUM_ASSET) = mSumTotal(CONST_SUM_ASSET) + Format(mArray(Index, CONST_SUM_ASSET), "###0.00")
      mSumTotal(CONST_DEPREC_VALUE) = mSumTotal(CONST_DEPREC_VALUE) + Format(mArray(Index, CONST_DEPREC_VALUE), "###0.00")
      mSumTotal(CONST_SUM_DEPREC) = mSumTotal(CONST_SUM_DEPREC) + Format(mArray(Index, CONST_SUM_DEPREC), "###0.00")
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Sum_Total")
   Err.Raise gErrhandler.LastErrNo, "Sum_Total", gErrhandler.LastErrMsg
End Sub

Private Sub Print_Sum_Total()
On Error GoTo ErrHandle
Dim strprintSum As String
Dim pCol() As Long
Dim cRow As String
      If FlagLastrow = True Then
         cRow = Row_id
      Else
         cRow = Row_id - 1
      End If
'      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      
      strprintSum = "รวมรหัสเครื่องจักร " & OldDoh_no & " มีเครื่องจักร " & Format(cRow, "#,##0") & " เครื่อง/คัน" & "|" & _
                    Format(mSumTotal(CONST_ASSET_FORWARD), "#,##0.00") & "|" & _
                    Format(mSumTotal(CONST_ASSET_OF_YEAR), "#,##0.00") & "|" & _
                    Format(mSumTotal(CONST_SUM_ASSET), "#,##0.00") & "|" & _
                    Format(mSumTotal(CONST_DEPREC_FORWARD), "#,##0.00") & "|" & _
                    Format(mSumTotal(CONST_DEPREC_VALUE), "#,##0.00") & "|" & _
                    Format(mSumTotal(CONST_DEPREC_ACCR), "#,##0.00") & "|" & _
                    Format(mSumTotal(CONST_SUM_DEPREC), "#,##0.00") & "|;"
      Call mVSP.AddTable(SUMTOTAL_FORMAT, "", strprintSum, pCol(), , , , , , True)

     mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY

     mLastYofPage = mVSP.currentY
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Sum_Total")
   Err.Raise gErrhandler.LastErrNo, "Print_Sum_Total", gErrhandler.LastErrMsg
End Sub

Private Sub Clear_mSumTotal()
On Error GoTo ErrHandle
   
      mSumTotal(CONST_ASSET_FORWARD) = 0
      mSumTotal(CONST_ASSET_OF_YEAR) = 0
      mSumTotal(CONST_SUM_ASSET) = 0
      mSumTotal(CONST_DEPREC_FORWARD) = 0
      mSumTotal(CONST_DEPREC_VALUE) = 0
      mSumTotal(CONST_DEPREC_ACCR) = 0
      mSumTotal(CONST_SUM_DEPREC) = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_mSumTotal")
   Err.Raise gErrhandler.LastErrNo, "Clear_mSumTotal", gErrhandler.LastErrMsg
End Sub
