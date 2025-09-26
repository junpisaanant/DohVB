VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR606"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements ClsReport
Private Const MODULE_NAME = "clsRptEMSR606"
Private Const SCREEN_ID = "EMSR606"
Private Const TITLE_NAME = "รายงานสรุปใบสั่งซื้อ/ใบสั่งจ้าง (พ.1-28)"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<20|^50|>30" & VSP_NEW_LINE
Private Const COLUMN_FORMAT  As String = "^10|^15|^15|^15|^15|^15|^15" & VSP_NEW_LINE
Private Const COLUMN_FORMAT_2  As String = "^10|^5|^10|^5|^10|^5|^10|^5|^10|^5|^10|^5|^10" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "^10|>5|>10|>5|>10|>5|>10|>5|>10|>5|>10|>5|>10" & VSP_NEW_LINE



Private Const CONST_COL_COUNT = 16
Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_SUB_CODE = 2
Private Const CONST_ORG_NAME = 3
Private Const CONST_COUNT_REPAIR = 4
Private Const CONST_PRICE_REPAIR = 5
Private Const CONST_COUNT_STOCK = 6
Private Const CONST_PRICE_STOCK = 7
Private Const CONST_COUNT_W_HOUSE = 8
Private Const CONST_PRICE_W_HOUSE = 9
Private Const CONST_COUNT_EMPLOY = 10
Private Const CONST_PRICE_EMPLOY = 11
Private Const CONST_COUNT_OTHER_ORG = 12
Private Const CONST_PRICE_OTHER_ORG = 13
Private Const CONST_COUNT_TOTAL = 14
Private Const CONST_PRICE_TOTAL = 15

Private totalCountRepair As Long
Private totalAmountRepair As Long
Private totalCountStock As Long
Private totalAmountStock As Long
Private totalCountWHouse As Long
Private totalAmountWHouse As Long
Private totalCountEmploy As Long
Private totalAmountEmploy As Long
Private totalCountOtherOrg As Long
Private totalAmountOtherOrg As Long
Private totalCountSumm As Long
Private totalAmountSumm As Long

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
Dim RowCount As Long
Dim rcode As Long
Dim pData() As String
Dim strprint As String
Dim pDataReturn() As String
Dim flagLastRec As Boolean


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

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
On Error GoTo ErrHandle
   Set mCgrdArray = RHS
   mCgrdArray.init (CONST_COL_COUNT)
   
   Exit Property
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_CGridArray")
    Err.Raise gErrhandler.LastErrNo, "clsReport_CGridArray", gErrhandler.LastErrMsg
End Property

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
   If Not mCgrdArray Is Nothing Then
      clsReport_Previews = Operate(Errcode)
      Exit Function
   End If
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

   
   Set mCgrdArray = New CgrdArray
   
   If Not Operate(Errcode) Then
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

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function


Private Sub mVSP_EndPage()
On Error GoTo ErrHandle


      If flagLastRec = True Then
         mvsp.CancelPrintFile = False
      Else
         mvsp.CancelPrintFile = True
      End If
      
      Call printfooter

      mvsp.CancelPrintFile = False
     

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
   Dim strbudgetname As String
   Dim strYear As String
   Dim strDate As String
   Dim strType As String
   
   Dim strOrgCodeFrom As String
   Dim strOrgNameFrom As String
   Dim strOrgCodeTo As String
   Dim strOrgNameTo As String
   Dim strOrgCondition As String
   Dim strdateFr As String
   Dim strdateTo  As String
   Dim pCol() As Long
   Dim strformat As String
   With mvsp
      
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

      strType = frmEMSS614.cboType.Text
      strYear = frmEMSS614.txtyear(0).Text
      
      .TableBorder = tbNone
      
      
      .FontName = G_FONTNAMETOP
      strDate = GetServerUserDate(True)
      
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME & "|" & VSP_NEW_LINE, pCol)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "||" & "วันที่พิมพ์ : " & strDate & VSP_NEW_LINE, pCol)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 1)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
      
      
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE

      If gCurrBudgetType = "F" Then
         strbudgetname = gBudgetType.NonGov_Desc
      ElseIf gCurrBudgetType = "B" Then
         strbudgetname = gBudgetType.Gov_Desc
      End If
      strformat = "<90|>10" & VSP_NEW_LINE

      strOrgCodeFrom = mParam("FROM_ORG_FULL_CODE")
      strOrgNameFrom = mParam("FROM_ORG_FULL_NAME")
      strOrgCodeTo = mParam("TO_ORG_FULL_CODE")
      strOrgNameTo = mParam("TO_ORG_FULL_NAME")
      strOrgCondition = ""
      
      If strOrgCodeFrom <> "" And strOrgCodeTo <> "" Then
         strOrgCondition = "เงื่อนไข : ศูนย์เครื่องจักรกล" & " จาก " & strOrgCodeFrom & " : " & strOrgNameFrom & _
                           "  ถึง   " & strOrgCodeTo & " : " & strOrgNameTo & "  "
      ElseIf strOrgCodeFrom <> "" Then
          strOrgCondition = "เงื่อนไข : ศูนย์เครื่องจักรกล" & strOrgCodeFrom & " : " & strOrgNameFrom & "  "
      End If
      
      strdateFr = mParam("FROM_DATE")
      strdateTo = mParam("TO_DATE")
      If strdateFr <> "" And strdateTo <> "" Then
         If strOrgCondition <> "" Then strOrgCondition = strOrgCondition & " , "
         strdateFr = " ตั้งแต่วันที่ " & ThaiShortDate(strdateFr) & " ถึง " & ThaiShortDate(strdateTo)
      ElseIf strdateFr <> "" Then
         If strOrgCondition <> "" Then strOrgCondition = strOrgCondition & " , "
         strdateFr = " ประจำวันที่" & ThaiShortDate(strdateFr)
      End If
      
      
      
      Call .AddTable(strformat, "", strOrgCondition & strdateFr & "|" & "หน่วยนับ : ใบ" & VSP_NEW_LINE, pCol)
      
      Call PrintHeader
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
      .CancelPrintFile = False
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub




Private Function GetData(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   Dim lngRowCount As Long, lngColCount As Long
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long
   Dim sData As String
   Dim OrgID As String
   Dim OrgName As String
   Dim lRows As Long, lCols As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
   
   GetData = False


   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data

   If mParam("FROM_DATE") <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", mParam("FROM_DATE")) Then GoTo BEFORE_EXIT
   End If
   If mParam("TO_DATE") <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "TO_DATE", mParam("TO_DATE")) Then GoTo BEFORE_EXIT
   End If

   If mParam("FROM_ORG_CODE") <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_CODE", mParam("FROM_ORG_CODE")) Then GoTo BEFORE_EXIT                  'รหัสอ้างอิงหน่วยงาน
   End If

   If mParam("TO_ORG_CODE") <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "TO_ORG_CODE", mParam("TO_ORG_CODE")) Then GoTo BEFORE_EXIT                  'รหัสอ้างอิงหน่วยงาน
   End If

   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", gSTATUS_CANCEL) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_SrhF128", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not modUtil.SASDShow_Return_Get(gSASc, rcode, Errcode) Then
      If Errcode <> "1004" Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
   ReDim pDataReturn(0 To CONST_COL_COUNT - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)
   
   Set mCgrdArray = New CgrdArray
   mCgrdArray.init (CONST_COL_COUNT)
   mCgrdArray.Clear
   

   
'   Output Data
      For lRows = 0 To RowCount - 1
         lCols = 1
         
         sData = SASDGetValue_Array(gSASc, rcode, "RECORD", lRows)

         OrgID = GetParam(sData, lCols, bEOF)
         pData(CONST_ORG_CODE) = GetParam(sData, lCols, bEOF) & "-" & GetParam(sData, lCols, bEOF)
         OrgName = GetParam(sData, lCols, bEOF)
         
         pData(CONST_COUNT_REPAIR) = Format_Number(GetParam(sData, lCols, bEOF), 0)
        ' totalCountRepair = totalCountRepair + pData(CONST_COUNT_REPAIR)
         pData(CONST_PRICE_REPAIR) = Format_Number(GetParam(sData, lCols, bEOF))
        'totalAmountRepair = totalAmountRepair + pData(CONST_PRICE_REPAIR)
         pData(CONST_COUNT_STOCK) = Format_Number(GetParam(sData, lCols, bEOF), 0)
        ' totalCountStock = totalCountStock + pData(CONST_COUNT_STOCK)
         pData(CONST_PRICE_STOCK) = Format_Number(GetParam(sData, lCols, bEOF))
         'totalAmountStock = totalAmountStock + pData(CONST_PRICE_STOCK)
         pData(CONST_COUNT_W_HOUSE) = Format_Number(GetParam(sData, lCols, bEOF), 0)
         'totalCountWHouse = totalCountWHouse + pData(CONST_COUNT_W_HOUSE)
         pData(CONST_PRICE_W_HOUSE) = Format_Number(GetParam(sData, lCols, bEOF))
        ' totalAmountWHouse = totalAmountWHouse + pData(CONST_PRICE_W_HOUSE)
         pData(CONST_COUNT_EMPLOY) = Format_Number(GetParam(sData, lCols, bEOF), 0)
         'totalCountEmploy = totalCountEmploy + pData(CONST_COUNT_EMPLOY)
         pData(CONST_PRICE_EMPLOY) = Format_Number(GetParam(sData, lCols, bEOF))
         'totalAmountEmploy = totalAmountEmploy + pData(CONST_PRICE_EMPLOY)
         pData(CONST_COUNT_OTHER_ORG) = Format_Number(GetParam(sData, lCols, bEOF), 0)
        ' totalCountOtherOrg = totalCountOtherOrg + pData(CONST_COUNT_OTHER_ORG)
         pData(CONST_PRICE_OTHER_ORG) = Format_Number(GetParam(sData, lCols, bEOF))
        ' totalAmountOtherOrg = totalAmountOtherOrg + pData(CONST_PRICE_OTHER_ORG)
         pData(CONST_COUNT_TOTAL) = Format_Number(CDbl(pData(CONST_COUNT_REPAIR)) + CDbl(pData(CONST_COUNT_STOCK)) + _
                           CDbl(pData(CONST_COUNT_W_HOUSE)) + CDbl(pData(CONST_COUNT_EMPLOY)) + _
                           CDbl(pData(CONST_COUNT_OTHER_ORG)), 0)
         
        ' totalCountSumm = totalCountSumm + pData(CONST_COUNT_TOTAL)
         pData(CONST_PRICE_TOTAL) = Format_Number(CDbl(pData(CONST_PRICE_REPAIR)) + CDbl(pData(CONST_PRICE_STOCK)) + _
                           CDbl(pData(CONST_PRICE_W_HOUSE)) + CDbl(pData(CONST_PRICE_EMPLOY)) + _
                           CDbl(pData(CONST_PRICE_OTHER_ORG)))

        ' totalAmountSumm = totalAmountSumm + pData(CONST_PRICE_TOTAL)
         mCgrdArray.Add pData()

      Next lRows
 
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
Dim strprint As String
Dim pCol() As Long

   Operate = False
       If mCgrdArray.ItemCount > 0 Then GoTo PRINT_REPORT
       
       If Not GetData(Errcode) Then Exit Function
PRINT_REPORT:
      With mvsp

         .MarginTop = G_MARGINTOP
         .MarginBottom = G_MARGINBOTTOM
         .MarginLeft = 500 'G_MARGINLEFT
         .MarginRight = 500 'G_MARGINRIGHT
         .Orientation = C_ORIENTATION
         .newlineSymbol = VSP_NEW_LINE
         .TableSep = VSP_TABLE_SEP
         m_PWidth = mvsp.PageWidth
         m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
         flagLastRec = False
'/////////////////////////////////StartDoc//////////////////////////////////////

         .StartDoc
         
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 11
         .FontBold = G_FONTBOLDDETAIL
'         ReDim SUM_TOTAL(CONST_PRICE To CONST_SUM_ROW) As Double
'         ReDim SUM_TOTAL_ALL(CONST_PRICE To CONST_SUM_ROW) As Double
         
         
         totalCountRepair = 0
         totalAmountRepair = 0
         totalCountStock = 0
         totalAmountStock = 0
         totalCountWHouse = 0
         totalAmountWHouse = 0
         totalCountEmploy = 0
         totalAmountEmploy = 0
         totalCountOtherOrg = 0
         totalAmountOtherOrg = 0
         totalCountSumm = 0
         totalAmountSumm = 0
         
         
         'row 1
         .TableBorder = tbAll
         If val(mCgrdArray.ItemCount) > 0 Then
            For i = 1 To mCgrdArray.ItemCount
            totalCountRepair = totalCountRepair + mCgrdArray(i, CONST_COUNT_REPAIR)
            totalAmountRepair = totalAmountRepair + mCgrdArray(i, CONST_PRICE_REPAIR)
            totalCountStock = totalCountStock + mCgrdArray(i, CONST_COUNT_STOCK)
            totalAmountStock = totalAmountStock + mCgrdArray(i, CONST_PRICE_STOCK)
            totalCountWHouse = totalCountWHouse + mCgrdArray(i, CONST_COUNT_W_HOUSE)
            totalAmountWHouse = totalAmountWHouse + mCgrdArray(i, CONST_PRICE_W_HOUSE)
            totalCountEmploy = totalCountEmploy + mCgrdArray(i, CONST_COUNT_EMPLOY)
            totalAmountEmploy = totalAmountEmploy + mCgrdArray(i, CONST_PRICE_EMPLOY)
            totalCountOtherOrg = totalCountOtherOrg + mCgrdArray(i, CONST_COUNT_OTHER_ORG)
            totalAmountOtherOrg = totalAmountOtherOrg + mCgrdArray(i, CONST_PRICE_OTHER_ORG)
            totalCountSumm = totalCountSumm + mCgrdArray(i, CONST_COUNT_TOTAL)
            totalAmountSumm = totalAmountSumm + mCgrdArray(i, CONST_PRICE_TOTAL)
            
            strprint = mCgrdArray(i, CONST_ORG_CODE) & "|" & _
                       Format_Number(mCgrdArray(i, CONST_COUNT_REPAIR), 0) & "|" & _
                       Format_Number(mCgrdArray(i, CONST_PRICE_REPAIR)) & "|" & _
                       Format_Number(mCgrdArray(i, CONST_COUNT_STOCK), 0) & "|" & _
                       Format_Number(mCgrdArray(i, CONST_PRICE_STOCK)) & "|" & _
                       Format_Number(mCgrdArray(i, CONST_COUNT_W_HOUSE), 0) & "|" & _
                       Format_Number(mCgrdArray(i, CONST_PRICE_W_HOUSE)) & "|" & _
                       Format_Number(mCgrdArray(i, CONST_COUNT_EMPLOY), 0) & "|" & _
                       Format_Number(mCgrdArray(i, CONST_PRICE_EMPLOY)) & "|" & _
                       Format_Number(mCgrdArray(i, CONST_COUNT_OTHER_ORG), 0) & "|" & _
                       Format_Number(mCgrdArray(i, CONST_PRICE_OTHER_ORG)) & "|" & _
                       Format_Number(mCgrdArray(i, CONST_COUNT_TOTAL), 0) & "|" & _
                       Format_Number(mCgrdArray(i, CONST_PRICE_TOTAL)) & "|" & _
                       VSP_NEW_LINE

               Call mvsp.AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)

            Next i
'            Call PrintSumTotal(oldMOF_Date)
'            Call sumtotal_All
'            Call PrintSumTotal_ALL
'
            printSummary
            flagLastRec = True
         End If
         .EndDoc
         Call PrintOverlayPageNo(mvsp, , 0)
'///////////////////////////////  EndDoc  ///////////////////////////////////
      End With

   Operate = True


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function
Private Sub printSummary()
On Error GoTo ErrHandle
   Dim strFormar As String
   Dim strprint As String
   Dim pCol() As Long
   

   
   strprint = "รวม" & "|" & _
            Format_Number(totalCountRepair, 0) & "|" & _
            Format_Number(totalAmountRepair) & "|" & _
            Format_Number(totalCountStock, 0) & "|" & _
            Format_Number(totalAmountStock) & "|" & _
            Format_Number(totalCountWHouse, 0) & "|" & _
            Format_Number(totalAmountWHouse) & "|" & _
            Format_Number(totalCountEmploy, 0) & "|" & _
            Format_Number(totalAmountEmploy) & "|" & _
            Format_Number(totalCountOtherOrg, 0) & "|" & _
            Format_Number(totalAmountOtherOrg) & "|" & _
            Format_Number(totalCountSumm, 0) & "|" & _
            Format_Number(totalAmountSumm) & "|" & _
            VSP_NEW_LINE

   Call mvsp.AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
               
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printSummary")
   Err.Raise gErrhandler.LastErrNo, "printSummary", gErrhandler.LastErrMsg
End Sub
Private Sub printfooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String

   mvsp.FontName = G_FONTNAMEBOTTOM
   mvsp.FontSize = G_FONTSIZEBOTTOM
   mvsp.FontBold = G_FONTBOLDBOTTOM
   yy = mvsp.currentY
   XX = mvsp.currentX
   mvsp.currentX = mvsp.MarginLeft
   mvsp.currentY = mvsp.PageHeight - mvsp.MarginBottom + 50
   mvsp.DrawLine mvsp.MarginLeft, mvsp.currentY, mvsp.PageWidth - mvsp.MarginRight, mvsp.currentY
   mvsp.TextAlign = taLeftMiddle
   mvsp.Text = "รหัสรายงาน : " & SCREEN_ID
   mvsp.TextAlign = taCenterMiddle
   mvsp.Text = "กรมทางหลวง"
   mvsp.TextAlign = taRightMiddle
   mvsp.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mvsp.currentX = XX
   mvsp.currentY = yy
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim msizeH As Long
Dim mfntB As String
Dim strformat As String
Dim mYY As Double
Dim mYY2 As Double
Dim i As Long

   If Not mblnPrintHeader Then Exit Sub
   msizeH = mvsp.FontSize
   tbdTemp = mvsp.TableBorder
   mfntB = mvsp.FontBold
   mvsp.TableBorder = tbNone
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = G_FONTBOLDHEADER
   mYY = mvsp.currentY
                
    Call DrawLineHorizonSpecial(mvsp, pCol, COLUMN_FORMAT, 1, 7)
   sTableHead = "ศูนย์เครื่องจักรกล|ซื้อเพื่อซ่อม|ซื้อเพื่อเข้าคลังพัสดุ|ซื้อเพื่อเข้าโรงงาน|ขอจ้าง|ซื้อข้ามศูนย์เครื่องจักรกล|รวม"
   Call mvsp.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   Call DrawLineHorizonSpecial(mvsp, pCol, COLUMN_FORMAT, 2, 7)
   mYY2 = mvsp.currentY
   sTableHead = "|จำนวน|ราคา|จำนวน|ราคา|จำนวน|ราคา|จำนวน|ราคา|จำนวน|ราคา|จำนวน|ราคา" & VSP_NEW_LINE
   Call mvsp.AddTable(COLUMN_FORMAT_2, "", sTableHead, pCol(), , , , , False)
   Call DrawLineHorizonSpecial(mvsp, pCol, COLUMN_FORMAT, 1, 7)
   For i = 1 To 7
      Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT, i, mvsp.currentY, mYY)
   Next i
   Call mvsp.DrawLine(mvsp.PageWidth - mvsp.MarginRight, mvsp.currentY, mvsp.PageWidth - mvsp.MarginRight, mYY)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT_2, 2, mvsp.currentY, mYY2)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT_2, 3, mvsp.currentY, mYY2)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT_2, 4, mvsp.currentY, mYY2)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT_2, 5, mvsp.currentY, mYY2)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT_2, 6, mvsp.currentY, mYY2)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT_2, 7, mvsp.currentY, mYY2)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT_2, 8, mvsp.currentY, mYY2)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT_2, 9, mvsp.currentY, mYY2)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT_2, 10, mvsp.currentY, mYY2)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT_2, 11, mvsp.currentY, mYY2)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT_2, 12, mvsp.currentY, mYY2)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT_2, 13, mvsp.currentY, mYY2)
   mvsp.FontSize = msizeH
   mvsp.TableBorder = tbdTemp
   mvsp.FontBold = mfntB
   
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub sumtotal(Index As Long)
On Error GoTo ErrHandle

'   SUM_TOTAL(CONST_PRICE) = SUM_TOTAL(CONST_PRICE) + Format(mcgrdArray(Index, CONST_PRICE), "###0.00")
'   SUM_TOTAL(CONST_SUM_ROW) = SUM_TOTAL(CONST_SUM_ROW) + Format(mcgrdArray(Index, CONST_SUM_ROW), "###0.00")
'
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumTotal")
   Err.Raise gErrhandler.LastErrNo, "SumTotal", gErrhandler.LastErrMsg
End Sub

Private Sub sumtotal_All()
On Error GoTo ErrHandle

'   SUM_TOTAL_ALL(CONST_PRICE) = SUM_TOTAL_ALL(CONST_PRICE) + SUM_TOTAL(CONST_PRICE)
'   SUM_TOTAL_ALL(CONST_SUM_ROW) = SUM_TOTAL_ALL(CONST_SUM_ROW) + SUM_TOTAL(CONST_SUM_ROW)
'
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "sumtotal_All")
   Err.Raise gErrhandler.LastErrNo, "sumtotal_All", gErrhandler.LastErrMsg
End Sub

Private Sub Clear_Sumtotal()
On Error GoTo ErrHandle

'   SUM_TOTAL(CONST_PRICE) = 0
'   SUM_TOTAL(CONST_SUM_ROW) = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_Sumtotal")
   Err.Raise gErrhandler.LastErrNo, "Clear_Sumtotal", gErrhandler.LastErrMsg
End Sub

Private Sub Clear_Sumtotal_All()
On Error GoTo ErrHandle
'
'   SUM_TOTAL_ALL(CONST_PRICE) = 0
'   SUM_TOTAL_ALL(CONST_SUM_ROW) = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_Sumtotal")
   Err.Raise gErrhandler.LastErrNo, "Clear_Sumtotal", gErrhandler.LastErrMsg
End Sub



Private Function N02Dash(pString As Variant, Optional pformat As String, Optional ReplaceStr As String = "-") As String
On Error GoTo ErrHandle
   If val(Replace(pString, ",", "")) = 0 Then
      N02Dash = ReplaceStr
   Else
      If Len(pformat) > 0 Then
         N02Dash = Format$(pString, pformat)
      Else
         N02Dash = pString
      End If
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "N02Dash")
   Err.Raise gErrhandler.LastErrNo, "N02Dash", gErrhandler.LastErrMsg
End Function
  




