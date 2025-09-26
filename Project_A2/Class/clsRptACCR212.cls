VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR212"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport

Private Const TITLE_NAME As String = "รายงานแบบ EF22 (บัญชีย่อยลูกหนี้ค่าเช่า)"
Private Const C_ORIENTATION = orPortrait

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT  As String

Private mArray As CgrdArray
Private mArray_Detail As CgrdArray
Private mArray_Sum As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private SCREEN_ID As String
Private MODULE_NAME As String
Private hRenterName As String
Private hRenterCode As String
Private hReceiveAddr1 As String
Dim strPrint As String
Dim pcol() As Long
Dim i As Long
Dim tmpRenterCode As String

Dim isLastPage As Boolean

Private Enum col
   C_RENTER_ID
   C_RENTER_CODE
   C_RENTER_NAME
   C_RENTER_TITLE_NAME
   C_RENTER_FIRST_NAME
   C_RENTER_LAST_NAME
   C_RECEIVE_ADDR1
   C_REC_DETAIL
   C_COUNT
End Enum

Private Enum COL_DETAIL
   C_TYPE_ORDER
   C_DOC_DATE
   C_DOC_NO
   C_DETAIL
   C_DEBIT_AMT
   C_CREDIT_AMT
   C_REMAIN_AMT
   C_REMARK
   C_COUNT
End Enum

Private Sub Class_Initialize()
   On Error GoTo ErrHandle
   mblnPrintHeader = True
   mblnNewPage = True
   mblnBfooter = True
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
   On Error GoTo ErrHandle
   Call ClearParam
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
   On Error GoTo ErrHandle
   Call mParam.Add(varItem, strName)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
   err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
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
   err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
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
   err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub
Private Property Set clsReport_Excel(RHS As Object)
   On Error GoTo ErrHandle
   Set mExcel = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
   On Error GoTo ErrHandle
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errcode As Long) As Boolean
   On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   Set mArray_Detail = New CgrdArray
   Set mArray_Sum = New CgrdArray
   If Not Operate(errcode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Prints = Operate(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
   On Error GoTo ErrHandle

   '      Call PrintFooterGlobal(mvsp, SCREEN_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
   On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strBudget As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strFormat As String
   
   With mvsp
   
      If .CurrentPage <> 1 Then
         .CancelPrintFile = True
      End If
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
            
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP

      HEAD_FORMAT = "<25|^50|>!13|^!12;"
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!88|^!12|;", 2, 2)
      .StartTable
      Call .AddTable(HEAD_FORMAT, "", "|" & EF_HEADER & "||แบบ EF22", pcol())
      Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 4)
      .EndTable
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!88|^!12|;", 2, 2)
      
      strDate = "วันที่พิมพ์ : " & GetServerUserDate(True)
      .StartTable
        HEAD_FORMAT = "<25|^50|>25;"
        'Call .AddTable(HEAD_FORMAT, "", "|บัญชีย่อยลูกหนี้ค่าเช่า|", pcol())
        Call .AddTable_MAdj(HEAD_FORMAT, "|บัญชีย่อยลูกหนี้ค่าเช่า|" & strDate & "|;", pcol(), "0|0|1.6|;")
        
        Call .TableCell(False, tcFontBold, 1, 3)
        Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
        Call .TableCell(taRightMiddle, tcAlign, 1, 3)
      .EndTable
            
      Call .FreeLine
            
      .CancelPrintFile = False
            
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
   
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
   On Error GoTo ErrHandle

   Dim pcol() As Long
   Dim tbdTemp As TableBorderSettings

   Dim sTableHead As String
   If Not mblnPrintHeader Then Exit Sub
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbNone
   
   tmpRenterCode = mArray(i, col.C_RENTER_CODE)
   
   COLUMN_FORMAT2 = "<10|^50|^10|^30;"
   strPrint = "ชื่อ|" & hRenterName & "|รหัสลูกหนี้|" & hRenterCode
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
   Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
   Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 4)
   
   COLUMN_FORMAT2 = "<10|<90;"
   strPrint = "สถานที่|" & hReceiveAddr1
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
   Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
               
   mvsp.FreeLine
   mvsp.TableBorder = tbAll
   
   strPrint = "วันที่|เลขที่เอกสาร|รายละเอียด|เดบิต|เครดิต|คงเหลือ|หมายเหตุ"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol, "")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim RowCount As Long
   Dim pdata(0 To col.C_COUNT) As String
   Dim pData2(0 To COL_DETAIL.C_COUNT) As String
   Dim i As Long
   Dim strPrint As String
   Dim pcol() As Long
   Dim cls As clsPipeData

   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   
   If mParam("ORG_CODE_FROM") <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", Unformat_Org(mParam("ORG_CODE_FROM"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(mParam("ORG_CODE_TO"))) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", mParam("RENTER_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", mParam("RENTER_TYPE")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_RepACCR212", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "REC_COUNT"))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, RowPipe, RowCount, col.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call mArray.Init(col.C_COUNT)
   Call mArray_Detail.Init(COL_DETAIL.C_COUNT)
   Call mArray_Sum.Init(COL_DETAIL.C_COUNT)
   
   For i = 0 To RowCount - 1
      Call cls.SetValue(i, "RECORD")

      pdata(col.C_RENTER_ID) = cls.GetValue(i)
      pdata(col.C_RENTER_TITLE_NAME) = cls.GetValue(i)
      pdata(col.C_RENTER_FIRST_NAME) = cls.GetValue(i)
      pdata(col.C_RENTER_LAST_NAME) = cls.GetValue(i)
      pdata(col.C_RENTER_CODE) = cls.GetValue(i)
      pdata(col.C_RECEIVE_ADDR1) = cls.GetValue(i)
      pdata(col.C_REC_DETAIL) = gSaSc.SASDGetValue(rcode, "REC_COUNT_2[" & i & "]")
            
      pdata(col.C_RENTER_NAME) = Format_RenterName(pdata(col.C_RENTER_TITLE_NAME), pdata(col.C_RENTER_FIRST_NAME), pdata(col.C_RENTER_LAST_NAME))
      
      mArray.Add pdata
   Next i

   RowCount = val(gSaSc.SASDGetValue(rcode, "REC_COUNT_DETAIL"))
   If Not cls.Init(gSaSc, RowPipe, RowCount, COL_DETAIL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   For i = 0 To RowCount - 1
      Call cls.SetValue(i, "RECORD_2")

      pData2(COL_DETAIL.C_TYPE_ORDER) = cls.GetValue(i)
      pData2(COL_DETAIL.C_DOC_DATE) = ThaiDate(cls.GetValue(i))
      pData2(COL_DETAIL.C_DOC_NO) = cls.GetValue(i)
      pData2(COL_DETAIL.C_DETAIL) = cls.GetValue(i)
      pData2(COL_DETAIL.C_DEBIT_AMT) = cls.GetValue(i)
      pData2(COL_DETAIL.C_CREDIT_AMT) = cls.GetValue(i)
      pData2(COL_DETAIL.C_REMARK) = cls.GetValue(i)
      pData2(COL_DETAIL.C_REMAIN_AMT) = gSaSc.SASDGetValue(rcode, "REMAIN_AMT[" & i & "]")
            
      mArray_Sum.Add pData2
      
      pData2(COL_DETAIL.C_DEBIT_AMT) = Format_Money(pData2(COL_DETAIL.C_DEBIT_AMT))
      pData2(COL_DETAIL.C_CREDIT_AMT) = Format_Money(pData2(COL_DETAIL.C_CREDIT_AMT))
      pData2(COL_DETAIL.C_REMAIN_AMT) = Format_Money(pData2(COL_DETAIL.C_REMAIN_AMT))
            
      mArray_Detail.Add pData2
   Next i

   hRenterName = mArray(1, col.C_RENTER_NAME)
   hRenterCode = mArray(1, col.C_RENTER_CODE)
   hReceiveAddr1 = mArray(1, col.C_RECEIVE_ADDR1)

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(errcode As Long) As Boolean
   On Error GoTo ErrHandle

   Dim j As Long
   Dim lngDetailCount As Long
   Dim dblTextHieght As Double
   Dim bEndPage As Boolean
   
   Dim dTotalRemain As Double
   Dim rcDtl As Long

   Dim strDetail As String
   Dim strBuff() As String
   
   Dim clsSumm As New clsSummation
   
   Operate = False
   With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = "^10|<15|<27|>13|>13|>13|<9;"
      COLUMN_FORMAT = "^10|^15|^27|^13|^13|^13|^9;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      
      '      If Not GetData(errcode) Then Exit Function
      Call GetData(errcode)
      
      '/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      lngDetailCount = 1
      
      Call clsSumm.Init(COL_DETAIL.C_COUNT)
      
      For i = 1 To mArray.ItemCount
         For j = 1 To val(mArray(i, col.C_REC_DETAIL))
            
            strDetail = mArray_Detail(lngDetailCount, COL_DETAIL.C_DOC_DATE) & "|" & mArray_Detail(lngDetailCount, COL_DETAIL.C_DOC_NO) & "|" & _
               mArray_Detail(lngDetailCount, COL_DETAIL.C_DETAIL) & "|" & mArray_Detail(lngDetailCount, COL_DETAIL.C_DEBIT_AMT) & "|" & _
               mArray_Detail(lngDetailCount, COL_DETAIL.C_CREDIT_AMT) & "|" & mArray_Detail(lngDetailCount, COL_DETAIL.C_REMAIN_AMT) & "|" & _
               mArray_Detail(lngDetailCount, COL_DETAIL.C_REMARK)
            
            Call clsSumm.AddValuesV(mArray_Sum.RowData(lngDetailCount))
            
            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0|0|0.9|0|0|0|0")
           
            lngDetailCount = lngDetailCount + 1
         Next j
         
         dTotalRemain = clsSumm.GET_SUMMARY(COL_DETAIL.C_DEBIT_AMT) - clsSumm.GET_SUMMARY(COL_DETAIL.C_CREDIT_AMT)
         strBuff = clsSumm.GetGroupSummationAndReset("||รวม|{M}|{M}|{M}|")
         strDetail = "||รวม|" & strBuff(COL_DETAIL.C_DEBIT_AMT) & "|" & strBuff(COL_DETAIL.C_CREDIT_AMT) & "|" & Format_Money(CStr(dTotalRemain)) & "|"
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail & ";", pcol, "||||||")
         
         dblTextHieght = 0
         strDetail = "||||||"
         Call CalTable(mvsp, pcol, DETAIL_FORMAT, strDetail, dblTextHieght)
         Do While (.currentY + (dblTextHieght * 2)) < (.PageHeight - .MarginBottom)
            Call .AddTable(DETAIL_FORMAT, "", strDetail, pcol)
         Loop
            
         If i <> mArray.ItemCount Then
            hRenterName = mArray(i + 1, col.C_RENTER_NAME)
            hRenterCode = mArray(i + 1, col.C_RENTER_CODE)
            hReceiveAddr1 = mArray(i + 1, col.C_RECEIVE_ADDR1)
            rcDtl = val(mArray(i + 1, col.C_REC_DETAIL))
            .NewPage
         End If
            
      Next i
      
      isLastPage = True
         
      .EndDoc
      
   End With
           
   Operate = True

BEFORE_EXIT:
   Set clsSumm = Nothing
   Exit Function
ErrHandle:
   Set clsSumm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function
