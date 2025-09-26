VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR209"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME = "รายงานทะเบียนสรุปรายได้ดอกเบี้ยธนาคาร"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2 As String
Private DETAIL_FORMAT  As String
Private DETAIL_FORMAT_AMT As String

Private mArray As CgrdArray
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
Dim strPrint As String
Dim pcol() As Long
Dim OldEQTypeCode As String
Dim OldRentCode As String

Dim isLastPage As Boolean

Private Enum COL
   C_ORG_NAME
   C_ORG_CODE
   C_FUND_CODE
   C_BOOK_BANK_NO
   C_AMT_SEQ1
   C_AMT_SEQ2
   C_TOTAL_AMT
   C_RECEIVE_DATE_SEQ1
   C_SEND_AMT_SEQ1
   C_RECEIVE_DATE_SEQ2
   C_SEND_AMT_SEQ2
   C_TOTAL_SEND_AMT
   C_GF15_NO
   C_RCP_NO1
   C_RCP_NO2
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

      mvsp.CancelPrintFile = Not isLastPage
      
      Call PrintFooterGlobal(mvsp, SCREEN_ID)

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
   Dim sHeader1 As String
   Dim sHeader2 As String
   Dim sHeader3 As String
   Dim hasCon As Boolean
   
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
      
      sHeader1 = "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง"
      sHeader2 = TITLE_NAME & " ดอกเบี้ยประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
      sHeader3 = "" '" ดอกเบี้ยประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
      Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<23|^52|>25;", fmtHeader2:="<23|^52|>25;", fmtHeader3:="<23|^52|>25;")

'      HEAD_FORMAT = "<25|^50|>25;"
'      .FreeLine
'      '      Call .AddTable(HEAD_FORMAT, "", "|เงินทุนหมุนเวียนค่าเครื่องจักรกล กรมทางหลวง|", pcol())
'
'      .StartTable
'
'      strPrint = "|เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง"
'
'      strPrint = strPrint & "|วันที่พิมพ์: " & GetServerUserDate(True)
'
'      Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
'      Call .TableCell(False, tcFontBold, 1, 3)
'      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
'      .EndTable
'
'      HEAD_FORMAT = "<10|^80|>10;"
'
'      strPrint = "|" & TITLE_NAME & " ดอกเบี้ยประจำปีงบประมาณ " & mParam("BUDGET_YEAR") & "|"
'
'      Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
            
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      Call .FreeLine
      
      hasCon = False
      strPrint = "เงื่อนไข: "
      
      If mParam("PERIOD") <> "" Then
         strPrint = strPrint & ", งวดที่ " & mParam("PERIOD")
         hasCon = True
      End If
      
      If mParam("JR_RCP_BG_YEAR") <> "" Then
         If hasCon = True Then strPrint = strPrint & ", "
         strPrint = strPrint & "ปีงบฯ ที่เงินเข้ากระทรวงการคลัง " & mParam("JR_RCP_BG_YEAR")
         hasCon = True
      End If
      
      If mParam("ORG_CODE_FROM") <> gConstOrgFormat Then
         If hasCon = True Then strPrint = strPrint & ", "
         If mParam("ORG_CODE_FROM") <> mParam("ORG_CODE_TO") Then
            strPrint = strPrint & "หน่วยงาน " & mParam("ORG_CODE_FROM") & " ถึง " & mParam("ORG_CODE_TO")
         Else
            strPrint = strPrint & "หน่วยงาน " & mParam("ORG_CODE_FROM") & "  " & mParam("ORG_NAME_FROM")
         End If
      End If
            
      strPrint = strPrint & "|"
      
      Call .AddTable("100|;", "", strPrint, pcol())
      
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

      .CancelPrintFile = False
   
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

Dim dblTmpCurY As Double
Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER - 1
   mvsp.FontBold = False
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 13)
   dblTmpCurY = mvsp.currentY
   strPrint = "หน่วยงาน|รหัส|ศูนย์ต้นทุน|เลขที่บัญชี|ดอกเบี้ย||เลขที่|จำนวนเงิน|งวด 1||งวด 2||จำนวนเงินรวม"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol(), "")
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 5, 6)
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 9, 12)
   
   strPrint = "||||งวด 1|งวด 2|GF15|รวม|วันที่เงินเข้า|จำนวนเงินเข้า|วันที่เงินเข้า|จำนวนเงินเข้า|ในระบบ"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol(), "")
   
   strPrint = "||||||||ในระบบ GFMIS|ในระบบ GFMIS|ในระบบ GFMIS|ในระบบ GFMIS| GFMIS"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol(), "")
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 13)
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 1, dblTmpCurY, mvsp.currentY)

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
Dim pData(0 To COL.C_COUNT) As String
Dim i As Long
Dim strPrint As String
Dim pcol() As Long
Dim cls As clsPipeData

   GetData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JR_RCP_BG_YEAR", mParam("JR_RCP_BG_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RPT_FORMAT", "1") Then GoTo BEFORE_EXIT
      
   If mParam("ORG_CODE_FROM") <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", Unformat_Org(mParam("ORG_CODE_FROM"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(mParam("ORG_CODE_TO"))) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("PERIOD") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DPS_INT_SEQ_NO", mParam("PERIOD")) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "A2_RepACCR209", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.C_FUND_CODE, "FUND_CODE")
   Call cls.SetValue(COL.C_BOOK_BANK_NO, "BOOK_BANK_NO")
   Call cls.SetValue(COL.C_AMT_SEQ1, "AMT_SEQ1")
   Call cls.SetValue(COL.C_AMT_SEQ2, "AMT_SEQ2")
   Call cls.SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL.C_RECEIVE_DATE_SEQ1, "RECEIVE_DATE_SEQ1")
   Call cls.SetValue(COL.C_SEND_AMT_SEQ1, "SEND_AMT_SEQ_1")
   Call cls.SetValue(COL.C_RECEIVE_DATE_SEQ2, "RECEIVE_DATE_SEQ2")
   Call cls.SetValue(COL.C_SEND_AMT_SEQ2, "SEND_AMT_SEQ_2")
   Call cls.SetValue(COL.C_TOTAL_SEND_AMT, "TOTAL_SEND_AMT")
   Call cls.SetValue(COL.C_GF15_NO, "GF15_NO")
   Call cls.SetValue(COL.C_RCP_NO1, "RCP_NO1")
   Call cls.SetValue(COL.C_RCP_NO2, "RCP_NO2")
   
   Call mArray.Init(COL.C_COUNT)
   For i = 0 To RowCount - 1
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pData(COL.C_ORG_CODE) = cls.GetValue(COL.C_ORG_CODE)
      pData(COL.C_FUND_CODE) = cls.GetValue(COL.C_FUND_CODE)
      pData(COL.C_BOOK_BANK_NO) = Format_BookBankNo(cls.GetValue(COL.C_BOOK_BANK_NO))
      pData(COL.C_AMT_SEQ1) = Format_Money(cls.GetValue(COL.C_AMT_SEQ1))
      pData(COL.C_AMT_SEQ2) = Format_Money(cls.GetValue(COL.C_AMT_SEQ2))
      pData(COL.C_TOTAL_AMT) = Format_Money(cls.GetValue(COL.C_TOTAL_AMT))
      pData(COL.C_RECEIVE_DATE_SEQ1) = ThaiDate(cls.GetValue(COL.C_RECEIVE_DATE_SEQ1))
      pData(COL.C_SEND_AMT_SEQ1) = Format_Money(cls.GetValue(COL.C_SEND_AMT_SEQ1))
      pData(COL.C_RECEIVE_DATE_SEQ2) = ThaiDate(cls.GetValue(COL.C_RECEIVE_DATE_SEQ2))
      pData(COL.C_SEND_AMT_SEQ2) = Format_Money(cls.GetValue(COL.C_SEND_AMT_SEQ2))
      pData(COL.C_TOTAL_SEND_AMT) = Format_Money(cls.GetValue(COL.C_TOTAL_SEND_AMT))
      pData(COL.C_GF15_NO) = cls.GetValue(COL.C_GF15_NO)
      pData(COL.C_RCP_NO1) = cls.GetValue(COL.C_RCP_NO1)
      pData(COL.C_RCP_NO2) = cls.GetValue(COL.C_RCP_NO2)

      mArray.Add pData
   Next i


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
Dim i As Long
Dim strDetail As String
Dim dblAmt1 As Double
Dim dblAmt2 As Double
Dim dblAmt As Double
Dim dblGFMISAmt1 As Double
Dim dblGFMISAmt2 As Double
Dim dblGFMISAmt As Double
Dim dblTextHieght As Double
Dim rcpDtl1 As String
Dim rcpDtl2 As String

   Operate = False
      With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = "<13|^4|^7|^8|>6|>6|^8|>7|^9|>7|^9|>7|>7;"
      COLUMN_FORMAT2 = "^13|^4|^7|^8|^6|^6|^8|^7|^9|^7|^9|^7|^!7;"
      DETAIL_FORMAT_AMT = "^0|^0|^0|>32|>6|>6|^8|>7|>9|>7|>9|>7|>7;"
      COLUMN_FORMAT = "^13|^4|^7|^8|^12|^0|^8|^7|^16|^0|^16|^0|^!7;"
      
      
      'DETAIL_FORMAT_AMT = ">37|>6|>6|>6|>9|>9|>9|>9|>9;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT - 100
      .MarginRight = G_MARGINRIGHT - 100
      .Orientation = C_ORIENTATION
'      If Not GetData(errcode) Then Exit Function
      Call GetData(errcode)
      
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 1
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If
      
         dblAmt1 = 0
         dblAmt2 = 0
         dblAmt = 0
         dblGFMISAmt1 = 0
         dblGFMISAmt2 = 0
         dblGFMISAmt = 0
         For i = 1 To mArray.ItemCount
            rcpDtl1 = mArray(i, COL.C_RCP_NO1) & vbCrLf & mArray(i, COL.C_RECEIVE_DATE_SEQ1)
            rcpDtl2 = mArray(i, COL.C_RCP_NO2) & vbCrLf & mArray(i, COL.C_RECEIVE_DATE_SEQ2)
            strDetail = mArray(i, COL.C_ORG_NAME) & "|" & mArray(i, COL.C_ORG_CODE) & "|" & mArray(i, COL.C_FUND_CODE) & "|" & _
                              mArray(i, COL.C_BOOK_BANK_NO) & "|" & mArray(i, COL.C_AMT_SEQ1) & "|" & mArray(i, COL.C_AMT_SEQ2) & "|" & _
                              mArray(i, COL.C_GF15_NO) & "|" & mArray(i, COL.C_TOTAL_AMT) & "|" & _
                              rcpDtl1 & "|" & mArray(i, COL.C_SEND_AMT_SEQ1) & "|" & _
                              rcpDtl2 & "|" & mArray(i, COL.C_SEND_AMT_SEQ2) & "|" & _
                              mArray(i, COL.C_TOTAL_SEND_AMT)

            dblTextHieght = 0
            Call CalTable(mvsp, pcol, DETAIL_FORMAT, strDetail, dblTextHieght)
            If i = mArray.ItemCount And (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
               .NewPage
            End If
            
            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0.99|0|0|0|0|0|0|0|0|00|0|0|0")
            
            dblAmt1 = dblAmt1 + CDbl(Unformat_Money(mArray(i, COL.C_AMT_SEQ1)))
            dblAmt2 = dblAmt2 + CDbl(Unformat_Money(mArray(i, COL.C_AMT_SEQ2)))
            dblAmt = dblAmt + CDbl(Unformat_Money(mArray(i, COL.C_TOTAL_AMT)))
            dblGFMISAmt1 = dblGFMISAmt1 + CDbl(Unformat_Money(mArray(i, COL.C_SEND_AMT_SEQ1)))
            dblGFMISAmt2 = dblGFMISAmt2 + CDbl(Unformat_Money(mArray(i, COL.C_SEND_AMT_SEQ2)))
            dblGFMISAmt = dblGFMISAmt + CDbl(Unformat_Money(mArray(i, COL.C_TOTAL_SEND_AMT)))
         Next i
         strDetail = "|||รวมทั้งสิ้น|" & Format_Money(str(dblAmt1)) & "|" & Format_Money(str(dblAmt2)) & "||" & Format_Money(str(dblAmt)) & "||" & _
                                 Format_Money(str(dblGFMISAmt1)) & "||" & Format_Money(str(dblGFMISAmt2)) & "|" & Format_Money(str(dblGFMISAmt))
         
         Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
         .StartTable

            Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
            Call .TableCell(True, tcFontBold, 1, 1, 1, 13)
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 13)
         .EndTable
        
        isLastPage = True
         
      .EndDoc
      
      Call PrintOverlayPageNo(mvsp)
      End With
           
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function


