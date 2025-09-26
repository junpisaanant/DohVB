VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR103"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR103"
Private Const SCREEN_ID = "EMSR103"
Private Const TITLE_NAME = "สรุปค่าเสื่อมราคาเครื่องจักร ประจำปีงบประมาณ "
Private Const TITLE_NAME2 = "เครื่องจักรกลประเภท"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<24|^53|>23;"
Private Const C_HEAD_FILE_FORMAT1 As String = "<77|>23;"
Private Const COLUMN_FORMAT  As String = "^!4|^!20|^!6|^!6|^!9|^!9|^!9|^!10|^!8|^!10|^!9;"
Private Const DETAIL_FORMAT  As String = ">!4|<!20|^!6|>!6|>!9|>!9|>!9|>!10|>!8|>!10|>!9;"
Private Const SUMTOTAL_FORMAT As String = ">!30|>!6|>!9|>!9|>!9|>!10|>!8|>!10|>!9|;"

Private Const CONST_COL_COUNT = 10
Private Const CONST_EQ_TYPE_CODE = 0
Private Const CONST_EQ_TYPE_NAME = 1
Private Const CONST_EQ_COUNT = 2
Private Const CONST_ASSET_FORWARD = 3
Private Const CONST_ASSET_OF_YEAR = 4
Private Const CONST_SUM_ASSET = 5
Private Const CONST_DEPREC_FORWARD = 6
Private Const CONST_DEPREC_VALUE = 7
Private Const CONST_DEPREC_ACCR = 8
Private Const CONST_SUM_ALL = 9

Dim RowCount As Long
Dim Rowcount2 As Long

Private mArray As CgrdArray
Private mArray2 As CgrdArray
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
Dim mDIFF_ASSET_VAL As Double
Dim mDIFF_DEPREC_VAL As Double
Dim mDIFF_DEPREC_Accr As Double
Dim mDIFF_SUM_ALL As Double
Dim Tot_ASSET As Double
Dim Tot_DE_FORWARD As Double
Dim Tot_DE_ACCR As Double
Dim Tot_SUM_ALL As Double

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

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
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

Private Function clsReport_Previews(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errcode As Long) As Boolean
   On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   Set mArray2 = New CgrdArray
   If Not GetData(errcode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
   If Not Operate(True, errcode) Then
   
   End If
   Previews = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Prints = Operate(False, errcode)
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

   '   If mLastYofPage > 0 Then
   '      Call mVSP.DrawLine(mVSP.MarginLeft, mStartYHeader, mVSP.MarginLeft, mLastYofPage)
   '   End If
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
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   Dim pCol() As Long
   Dim strSortItem As String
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
      '      strSortItem = frmEMSS126.cboSort.List(frmEMSS126.cboSort.ListIndex)
      
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      strDate = Left$(GetServerUserDate(True), 16)
      
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", gCurrBudgetEquipDesc & "|" & TITLE_NAME & mYear & "|" & "หน้าที่ : " & mVSP.CurrentPage & ";", pCol, , , , , , True)
      Call .TableCell(16, tcFontSize, 1, 1, 1, 2)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME2 & " : " & strtype & "|" & "วันที่พิมพ์ : " & strDate & ";", pCol, , , , , False, True)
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
   mStartYHeader = mVSP.currentY + 20
   
   sTableHead = "ลำดับ|รายละเอียดเครื่องจักร|รหัส|จำนวน|ทรัพย์สินยกมา|ทรัพย์สินเพิ่ม/ลด|รวมทรัพย์สิน|ค่าเสื่อมราคายกมา|ค่าเสื่อมราคา|ค่าเสื่อมราคาสะสม|ทรัพย์สินสุทธิ;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   sTableHead = "ที่|||คัน / เครื่อง|1 ต.ค. " & yy - 1 & "|ระหว่างปี|ณ 30 ก.ย. " & yy & "|1 ต.ค. " & yy - 1 & "|ปี " & mYear & "|ณ 30 ก.ย." & yy & "|ณ 30 ก.ย. " & yy & ";"
   mVSP.TableBorder = tbBottom
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   Call DrawLineVerticalSpecial(mVSP, pCol, COLUMN_FORMAT, 1, mVSP.currentY, mStartYHeader)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim lngRowCount As Long, lngColCount As Long
   Dim lngRowCount2 As Long, lngColCount2 As Long
   Dim pData() As String, pDataReturn() As String
   Dim pData2() As String, pDataReturn2() As String
   Dim i As Long
   Dim strprint As String
   Dim pCol() As Long
   GetData = False
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_COND_CODE", mParam("RENT_COND_CODE")) Then GoTo BEFORE_EXIT
   If mParam("BUDGET_YEAR") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   End If
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_RepEMSR103", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, errcode) Then
      If errcode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   lngRowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   lngColCount = val(SASDGetValue(gSaSc, rcode, COL_COUNT))
   lngRowCount2 = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_2"))
   lngColCount2 = val(SASDGetValue(gSaSc, rcode, "COL_COUNT_2"))
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   mArray.Clear
   sData = gSaSc.SASDGetValue(rcode, row_count)
   RowCount = val(sData)
   With mVSP
      Set mArray = New CgrdArray
      mArray.init (CONST_COL_COUNT)
      mArray.Clear
      For i = 0 To RowCount - 1
         Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
         pData(CONST_EQ_TYPE_CODE) = pDataReturn(CONST_EQ_TYPE_CODE)    '0
         pData(CONST_EQ_TYPE_NAME) = pDataReturn(CONST_EQ_TYPE_NAME)   '1
         pData(CONST_EQ_COUNT) = pDataReturn(CONST_EQ_COUNT)           '2
         pData(CONST_ASSET_FORWARD) = pDataReturn(CONST_ASSET_FORWARD)  '3
         pData(CONST_ASSET_OF_YEAR) = pDataReturn(CONST_ASSET_OF_YEAR)  '4
         pData(CONST_SUM_ASSET) = pDataReturn(CONST_SUM_ASSET)          '5
         pData(CONST_DEPREC_FORWARD) = pDataReturn(CONST_DEPREC_FORWARD)  '6
         pData(CONST_DEPREC_VALUE) = pDataReturn(CONST_DEPREC_VALUE)      '7
         pData(CONST_DEPREC_ACCR) = pDataReturn(CONST_DEPREC_ACCR)        '8
         pData(CONST_SUM_ALL) = pDataReturn(CONST_SUM_ALL)                '9
         mArray.Add pData()
      Next i
      
      If lngRowCount2 > 0 Then
         ReDim pDataReturn2(0 To lngColCount2 - 1) As String
         ReDim pData2(0 To CONST_COL_COUNT - 1) As String
      
         mArray2.Clear
         sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT_2")
         Rowcount2 = val(sData)
         With mVSP
            Set mArray2 = New CgrdArray
            mArray2.init (CONST_COL_COUNT)
            mArray2.Clear
            For i = 0 To Rowcount2 - 1
               Call GetData_Record_Array_2(gSaSc, rcode, pDataReturn2, i)
               pData(CONST_EQ_TYPE_CODE) = pDataReturn2(CONST_EQ_TYPE_CODE)    '0
               pData(CONST_EQ_TYPE_NAME) = pDataReturn2(CONST_EQ_TYPE_NAME)   '1
               pData(CONST_EQ_COUNT) = pDataReturn2(CONST_EQ_COUNT)           '2
               pData(CONST_ASSET_FORWARD) = pDataReturn2(CONST_ASSET_FORWARD)  '3
               pData(CONST_ASSET_OF_YEAR) = pDataReturn2(CONST_ASSET_OF_YEAR)  '4
               pData(CONST_SUM_ASSET) = pDataReturn2(CONST_SUM_ASSET)          '5
               pData(CONST_DEPREC_FORWARD) = pDataReturn2(CONST_DEPREC_FORWARD)  '6
               pData(CONST_DEPREC_VALUE) = pDataReturn2(CONST_DEPREC_VALUE)      '7
               pData(CONST_DEPREC_ACCR) = pDataReturn2(CONST_DEPREC_ACCR)        '8
               pData(CONST_SUM_ALL) = pDataReturn2(CONST_SUM_ALL)                '9
               mArray2.Add pData()
            Next i
         End With
      End If
   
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

Private Function Operate(blnPreview As Boolean, errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim i As Long, j As Long
   Dim strprint As String
   Dim pCol() As Long
   Dim oldASSET_of_Y As String
   Dim oldDEPREC_VALUE As String
   Dim oldDEPREC_ACCR As String
   Dim flag_Chk_ASSET As Boolean
   Dim flag_Chk_DEPREC_VAL As Boolean
   Dim flag_Chk_DEPREC_ACCR As Boolean
   Dim flag_Chk_Sum_all As Boolean
   ReDim mSumTotal(CONST_EQ_COUNT To CONST_SUM_ALL) As Double
   
   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      flaglastrec = False
      mYear = mParam("BUDGET_YEAR")
      yy = Right$(mYear, 2)
      .StartDoc
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12
      .FontBold = G_FONTBOLDDETAIL
      
      For i = 1 To mArray.ItemCount
         Row_id = Row_id + 1
         flag_Chk_ASSET = False
         flag_Chk_DEPREC_VAL = False
         flag_Chk_DEPREC_ACCR = False
         flag_Chk_Sum_all = False
         If Rowcount2 > 0 Then
            For j = 1 To mArray2.ItemCount
               If mArray(i, CONST_EQ_TYPE_CODE) = mArray2(j, CONST_EQ_TYPE_CODE) Then
                  If val(mArray2(j, CONST_ASSET_OF_YEAR)) < 0 Then
                     mDIFF_ASSET_VAL = Format(mArray(i, CONST_ASSET_OF_YEAR), "###0.00") - Format(mArray2(j, CONST_ASSET_OF_YEAR), "###0.00")
                     oldASSET_of_Y = Format(val(mArray2(j, CONST_ASSET_OF_YEAR)), "#,##0.00")
                     flag_Chk_ASSET = True
                  End If
                  If val(mArray2(j, CONST_DEPREC_FORWARD)) <> 0 Then
                     'mDIFF_DEPREC_VAL = Format(mArray(i, CONST_DEPREC_FORWARD), "###0.00") - Format(mArray2(j, CONST_DEPREC_FORWARD), "###0.00")
                     oldDEPREC_VALUE = Format(val(mArray2(j, CONST_DEPREC_FORWARD)), "#,##0.00")
                     flag_Chk_DEPREC_VAL = True
                  End If
                  If val(mArray2(j, CONST_DEPREC_ACCR)) <> 0 Then
                     '                     mDIFF_DEPREC_Accr = Format(mArray(i, CONST_DEPREC_ACCR), "###0.00") - Format(mArray2(j, CONST_DEPREC_ACCR), "###0.00")
                     oldDEPREC_ACCR = Format(val(mArray2(j, CONST_DEPREC_ACCR)), "#,##0.00")
                     flag_Chk_DEPREC_ACCR = True
                  End If
                  If val(mArray2(j, CONST_SUM_ALL)) <> 0 Then
                     mDIFF_SUM_ALL = Format(mArray(i, CONST_SUM_ALL), "###0.00") - Format(mArray2(j, CONST_SUM_ALL), "###0.00")
                     flag_Chk_Sum_all = True
                  End If

                  Exit For
               End If
            Next j
         End If
   
         strprint = Row_id & "|" & mArray(i, CONST_EQ_TYPE_NAME) & "|"
   
         strprint = strprint & mArray(i, CONST_EQ_TYPE_CODE) & "|" & mArray(i, CONST_EQ_COUNT) & "|"
   
         strprint = strprint & Format(mArray(i, CONST_ASSET_FORWARD), "#,##0.00") & "|"
         '** ASSET_OF_YEAR
         If flag_Chk_ASSET Then                         ' ถ้าค่าต่างมี  ให้พิมพ์ค่าต่างก่อน
            strprint = strprint & Format(mDIFF_ASSET_VAL, "#,##0.00") & "|"
            Tot_ASSET = Tot_ASSET + Format$(mDIFF_ASSET_VAL, "###0.00")
         Else
            strprint = strprint & Format(mArray(i, CONST_ASSET_OF_YEAR), "#,##0.00") & "|"
            Tot_ASSET = Tot_ASSET + Format$(mArray(i, CONST_ASSET_OF_YEAR), "###0.00")
         End If
         
         strprint = strprint & Format(mArray(i, CONST_SUM_ASSET), "#,##0.00") & "|"
         '** DEPREC_FORWARD
         strprint = strprint & Format(mArray(i, CONST_DEPREC_FORWARD), "#,##0.00") & "|"
         Tot_DE_FORWARD = Tot_DE_FORWARD + Format$(mArray(i, CONST_DEPREC_FORWARD), "###0.00")
         
         strprint = strprint & Format(mArray(i, CONST_DEPREC_VALUE), "#,##0.00") & "|"
         '** DEPREC_ACCR
         strprint = strprint & Format(mArray(i, CONST_DEPREC_ACCR), "#,##0.00") & "|"
         Tot_DE_ACCR = Tot_DE_ACCR + Format$(mArray(i, CONST_DEPREC_ACCR), "###0.00")
         '** SUM_ALL
         If flag_Chk_Sum_all Then
            strprint = strprint & Format(mDIFF_SUM_ALL, "#,##0.00") & ";"
            Tot_SUM_ALL = Tot_SUM_ALL + Format$(mDIFF_SUM_ALL, "###0.00")
         Else
            strprint = strprint & Format(mArray(i, CONST_SUM_ALL), "#,##0.00") & ";"
            Tot_SUM_ALL = Tot_SUM_ALL + Format$(mArray(i, CONST_SUM_ALL), "###0.00")
         End If
         
         Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
         
         If flag_Chk_ASSET Or flag_Chk_DEPREC_VAL Or flag_Chk_DEPREC_ACCR Or flag_Chk_Sum_all Then
            strprint = "||"
            strprint = strprint & "||"
            strprint = strprint & "|"
            strprint = strprint & oldASSET_of_Y & "|"
            Tot_ASSET = Tot_ASSET + Format$(oldASSET_of_Y, "###0.00")
            strprint = strprint & "|"
            strprint = strprint & oldDEPREC_VALUE & "|"
            Tot_DE_FORWARD = Tot_DE_FORWARD + Format$(oldDEPREC_VALUE, "###0.00")
            strprint = strprint & "|"
            strprint = strprint & oldDEPREC_ACCR & "|;"
            Tot_DE_ACCR = Tot_DE_ACCR + Format$(oldDEPREC_ACCR, "###0.00")
            
            Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
            mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
         Else
            mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
         End If

         Call Sum_Total(i)

      Next i
      If mArray.ItemCount > 0 Then
         FlagLastrow = True
         Call Print_Sum_Total
      End If
      .EndDoc
   
   End With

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

Private Sub Sum_Total(Index As Long)
   On Error GoTo ErrHandle

   mSumTotal(CONST_EQ_COUNT) = mSumTotal(CONST_EQ_COUNT) + Format(mArray(Index, CONST_EQ_COUNT), "###0")
   mSumTotal(CONST_ASSET_FORWARD) = mSumTotal(CONST_ASSET_FORWARD) + Format(mArray(Index, CONST_ASSET_FORWARD), "###0.00")
   '   mSumTotal(CONST_ASSET_OF_YEAR) = mSumTotal(CONST_ASSET_OF_YEAR) + Format(mArray(index, CONST_ASSET_OF_YEAR), "###0.00")
   mSumTotal(CONST_SUM_ASSET) = mSumTotal(CONST_SUM_ASSET) + Format(mArray(Index, CONST_SUM_ASSET), "###0.00")
   '   mSumTotal(CONST_DEPREC_FORWARD) = mSumTotal(CONST_DEPREC_FORWARD) + Format(mArray(index, CONST_DEPREC_FORWARD), "###0.00")
   mSumTotal(CONST_DEPREC_VALUE) = mSumTotal(CONST_DEPREC_VALUE) + Format(mArray(Index, CONST_DEPREC_VALUE), "###0.00")
   '   mSumTotal(CONST_DEPREC_ACCR) = mSumTotal(CONST_DEPREC_ACCR) + Format(mArray(index, CONST_DEPREC_ACCR), "###0.00")
   '   mSumTotal(CONST_SUM_ALL) = mSumTotal(CONST_SUM_ALL) + Format(mArray(index, CONST_SUM_ALL), "###0.00")
   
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
      
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      
   '      strprintSum = "รวม" & "|" & _
   '                    Format(mSumTotal(CONST_EQ_COUNT), "#,##0") & "|" & _
   '                    Format(mSumTotal(CONST_ASSET_FORWARD), "#,##0.00") & "|" & _
   '                    Format(mSumTotal(CONST_ASSET_OF_YEAR), "#,##0.00") & "|" & _
   '                    Format(mSumTotal(CONST_SUM_ASSET), "#,##0.00") & "|" & _
   '                    Format(mSumTotal(CONST_DEPREC_FORWARD), "#,##0.00") & "|" & _
   '                    Format(mSumTotal(CONST_DEPREC_VALUE), "#,##0.00") & "|" & _
   '                    Format(mSumTotal(CONST_DEPREC_ACCR), "#,##0.00") & "|" & _
   '                    Format(mSumTotal(CONST_SUM_ALL), "#,##0.00") & "|;"
   strprintSum = "รวม" & "|" & _
      Format(mSumTotal(CONST_EQ_COUNT), "#,##0") & "|" & _
      Format(mSumTotal(CONST_ASSET_FORWARD), "#,##0.00") & "|" & _
      Format(Tot_ASSET, "#,##0.00") & "|" & _
      Format(mSumTotal(CONST_SUM_ASSET), "#,##0.00") & "|" & _
      Format(Tot_DE_FORWARD, "#,##0.00") & "|" & _
      Format(mSumTotal(CONST_DEPREC_VALUE), "#,##0.00") & "|" & _
      Format(Tot_DE_ACCR, "#,##0.00") & "|" & _
      Format(Tot_SUM_ALL, "#,##0.00") & "|;"
      
   Call mVSP.AddTable(SUMTOTAL_FORMAT, "", strprintSum, pCol(), , , , , , True)
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
     
   mLastYofPage = mVSP.currentY
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Sum_Total")
   Err.Raise gErrhandler.LastErrNo, "Print_Sum_Total", gErrhandler.LastErrMsg
End Sub

