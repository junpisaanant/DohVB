VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR209_2"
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
Private DETAIL_FORMAT  As String
Private SUMMARY_FORMAT As String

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

Private Enum GCOL
    C_ORG_CODE
    C_ORG_NAME
    C_FUND_CODE
    C_BOOK_BANK_NO
    C_DPS_SEQ_NO
    C_RCP_DATE
    C_AWARE_DATE
    C_RCP_NO
    C_RCP_AMT
    C_TRANS_DATE
    C_TRANS_AMT
    C_TREASURY_RCP_DATE
    C_GF15_CENTER_NO
    C_TREASURY_RCP_AMT
    C_JR_RCP_BG_YEAR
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

      HEAD_FORMAT = "<25|^50|>25;"
      
      Call .AddTable(HEAD_FORMAT, "", "|เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|", pcol())
      
      .StartTable
         
      strPrint = "|" & TITLE_NAME
      strPrint = strPrint & "|วันที่พิมพ์: " & GetServerUserDate(True)
         
      Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
      Call .TableCell(False, tcFontBold, 1, 3)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
      
      strPrint = "|ดอกเบี้ยประจำปีงบประมาณ " & mParam("BUDGET_YEAR") & "|"

      Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      strPrint = "เงื่อนไข: "
      
      If mParam("PERIOD") <> "" Then
         strPrint = strPrint & " งวดที่ " & mParam("PERIOD")
      Else
         strPrint = strPrint & "งวดที่ ทั้งหมด"
      End If
      
      If mParam("JR_RCP_BG_YEAR") <> "" Then
         strPrint = strPrint & ", ปีงบฯ ที่เงินเข้ากระทรวงการคลัง " & mParam("JR_RCP_BG_YEAR")
      End If
      
      If mParam("ORG_CODE_FROM") <> gConstOrgFormat Then
         If mParam("ORG_CODE_FROM") <> mParam("ORG_CODE_TO") Then
            strPrint = strPrint & " , หน่วยงาน " & mParam("ORG_CODE_FROM") & " ถึง " & mParam("ORG_CODE_TO")
         Else
            strPrint = strPrint & " , หน่วยงาน " & mParam("ORG_CODE_FROM") & "  " & mParam("ORG_NAME_FROM")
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
   mvsp.FontSize = G_FONTSIZEHEADER - 2
   mvsp.FontBold = False
    
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 15)
   dblTmpCurY = mvsp.currentY
   strPrint = "หน่วยงาน|รหัส|ศูนย์ต้นทุน|เลขที่บัญชี|ดอกเบี้ย|วันที่|วันที่ธนาคาร|เลขที่|จำนวนเงินใน|วันที่ถอนเงินจาก|จำนวนเงิน|วันที่เงินเข้า|เลขที่ GF15|จำนวนเงินเข้า|ปีงบฯ"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol(), "")
   strPrint = "||||งวดที่|ใบเสร็จรับเงิน|คิดดอกเบี้ย|ใบเสร็จรับเงิน|ใบเสร็จรับเงิน|ระบบเบิกจ่าย|ที่ถอน|ในระบบ" & vbCrLf & "GFMIS|(ส่วนกลาง)|ในระบบ" & vbCrLf & "GFMIS|ที่เงิน" & vbCrLf & "เข้าคลัง"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol(), "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 15)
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
Dim pData(0 To GCOL.C_COUNT) As String
Dim i As Long
Dim strPrint As String
Dim pcol() As Long
Dim cls As clsPipeData

   GetData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JR_RCP_BG_YEAR", mParam("JR_RCP_BG_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RPT_FORMAT", "2") Then GoTo BEFORE_EXIT
      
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
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(GCOL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(GCOL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(GCOL.C_FUND_CODE, "FUND_CODE")
   Call cls.SetValue(GCOL.C_BOOK_BANK_NO, "BOOK_BANK_NO")
   Call cls.SetValue(GCOL.C_DPS_SEQ_NO, "DPS_SEQ_NO")
   Call cls.SetValue(GCOL.C_RCP_DATE, "RCP_DATE")
   Call cls.SetValue(GCOL.C_AWARE_DATE, "AWARE_DATE")
   Call cls.SetValue(GCOL.C_RCP_NO, "RCP_NO")
   Call cls.SetValue(GCOL.C_RCP_AMT, "RCP_AMT")
   Call cls.SetValue(GCOL.C_TRANS_DATE, "TRANS_DATE")
   Call cls.SetValue(GCOL.C_TRANS_AMT, "TRANS_AMT")
   Call cls.SetValue(GCOL.C_TREASURY_RCP_DATE, "TREASURY_RCP_DATE")
   Call cls.SetValue(GCOL.C_GF15_CENTER_NO, "GF15_CENTER_NO")
   Call cls.SetValue(GCOL.C_TREASURY_RCP_AMT, "TREASURY_RCP_AMT")
   Call cls.SetValue(GCOL.C_JR_RCP_BG_YEAR, "JR_RCP_BG_YEAR")
   
   Call mArray.Init(GCOL.C_COUNT)
   For i = 0 To RowCount - 1
      pData(GCOL.C_ORG_CODE) = cls.GetValue(GCOL.C_ORG_CODE)
      pData(GCOL.C_ORG_NAME) = cls.GetValue(GCOL.C_ORG_NAME)
      pData(GCOL.C_FUND_CODE) = cls.GetValue(GCOL.C_FUND_CODE)
      pData(GCOL.C_BOOK_BANK_NO) = Format_BookBankNo(cls.GetValue(GCOL.C_BOOK_BANK_NO))
      pData(GCOL.C_DPS_SEQ_NO) = cls.GetValue(GCOL.C_DPS_SEQ_NO)
      pData(GCOL.C_RCP_DATE) = ThaiDate(cls.GetValue(GCOL.C_RCP_DATE))
      pData(GCOL.C_AWARE_DATE) = ThaiDate(cls.GetValue(GCOL.C_AWARE_DATE))
      pData(GCOL.C_RCP_NO) = cls.GetValue(GCOL.C_RCP_NO)
      pData(GCOL.C_RCP_AMT) = Format_Money(cls.GetValue(GCOL.C_RCP_AMT))
      pData(GCOL.C_TRANS_DATE) = ThaiDate(cls.GetValue(GCOL.C_TRANS_DATE))
      pData(GCOL.C_TRANS_AMT) = Format_Money(cls.GetValue(GCOL.C_TRANS_AMT))
      pData(GCOL.C_TREASURY_RCP_DATE) = ThaiDate(cls.GetValue(GCOL.C_TREASURY_RCP_DATE))
      pData(GCOL.C_GF15_CENTER_NO) = cls.GetValue(GCOL.C_GF15_CENTER_NO)
      pData(GCOL.C_TREASURY_RCP_AMT) = Format_Money(cls.GetValue(GCOL.C_TREASURY_RCP_AMT))
      pData(GCOL.C_JR_RCP_BG_YEAR) = cls.GetValue(GCOL.C_JR_RCP_BG_YEAR)
      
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
Dim dblAmt3 As Double
Dim dblTextHieght As Double

   Operate = False
      With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      COLUMN_FORMAT = "^9|^3|^7|^7|^5|^7|^7|^9|^7|^7|^7|^7|^7|^7|^!4;"
      DETAIL_FORMAT = "<9|^3|^7|^7|^5|^7|^7|^9|>7|^7|>7|^7|^7|>7|^!4;"
      SUMMARY_FORMAT = "<0|^0|^0|^0|^0|^0|^0|>54|>7|^7|>7|^7|^7|>7|^!4;"
      
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT - 100
      .MarginRight = G_MARGINRIGHT - 100
      .Orientation = C_ORIENTATION
      
      Call GetData(errcode)
      
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 2
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If
      
         dblAmt1 = 0
         dblAmt2 = 0
         dblAmt3 = 0
         For i = 1 To mArray.ItemCount
            strDetail = mArray(i, GCOL.C_ORG_NAME) & "|" & mArray(i, GCOL.C_ORG_CODE) & "|" & mArray(i, GCOL.C_FUND_CODE) & "|" & _
                              mArray(i, GCOL.C_BOOK_BANK_NO) & "|" & mArray(i, GCOL.C_DPS_SEQ_NO) & "|" & mArray(i, GCOL.C_RCP_DATE) & "|" & _
                              mArray(i, GCOL.C_AWARE_DATE) & "|" & mArray(i, GCOL.C_RCP_NO) & "|" & mArray(i, GCOL.C_RCP_AMT) & "|" & _
                              mArray(i, GCOL.C_TRANS_DATE) & "|" & mArray(i, GCOL.C_TRANS_AMT) & "|" & _
                              mArray(i, GCOL.C_TREASURY_RCP_DATE) & "|" & mArray(i, GCOL.C_GF15_CENTER_NO) & "|" & _
                              mArray(i, GCOL.C_TREASURY_RCP_AMT) & "|" & mArray(i, GCOL.C_JR_RCP_BG_YEAR)

            dblTextHieght = 0
            Call CalTable(mvsp, pcol, DETAIL_FORMAT, strDetail, dblTextHieght)
            If i = mArray.ItemCount And (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
               .NewPage
            End If
            
            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0.9|0|0|0|0|0|0|0|0|0|0|0|0|0|0")
            
            dblAmt1 = dblAmt1 + CDbl(Unformat_Money(mArray(i, GCOL.C_RCP_AMT)))
            dblAmt2 = dblAmt2 + CDbl(Unformat_Money(mArray(i, GCOL.C_TRANS_AMT)))
            dblAmt3 = dblAmt3 + CDbl(Unformat_Money(mArray(i, GCOL.C_TREASURY_RCP_AMT)))
            
         Next i
         
         strDetail = "|||||||รวมทั้งสิ้น|" & Format_Money(str(dblAmt1)) & "||" & Format_Money(str(dblAmt2)) & "|||" & Format_Money(str(dblAmt3)) & "|"
         
         Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
         .StartTable

            Call .AddTable_MAdj(SUMMARY_FORMAT, strDetail, pcol, "")
            Call .TableCell(True, tcFontBold, 1, 1, 1, 15)
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 15)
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




