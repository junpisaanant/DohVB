VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR538"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME = "รายงานรายการบัญชีแยกประเภททั่วไป"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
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
Private mblnPrintDetailDone As Boolean
Private SCREEN_ID As String
Private MODULE_NAME As String
Private oldRcoNo As String

Dim strprint As String
Dim pcol() As Long
Dim isLastPage As Boolean

Dim mBfDate As String
Dim mBfDrAmt As Double
Dim mBfCrAmt As Double
Dim mBBalanceAmt As Double
Dim mAccNatureFlag As String

Private Enum COL
   C_JOURNAL_DATE
   C_ORG_CODE
   C_ORG_NAME
   C_JOURNAL_NO
   C_DOC_TYPE
   C_REF_DOC_NO
   C_JOURNAL_DESC
   C_DR_AMT
   C_CR_AMT
   C_YEAR_MONTH
   C_YEAR_MONTH_TH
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
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   mBfDate = ""
   mBfDrAmt = 0
   mBfCrAmt = 0
   mBBalanceAmt = 0
   mAccNatureFlag = ""
   If Not Operate(errcode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   Dim pcol() As Long
   
   mvsp.CancelPrintFile = Not isLastPage
   Call PrintFooterGlobal(mvsp, SCREEN_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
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
     
      sHeader1 = TITLE_NAME & " ประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
      If mParam("DATE_FR") <> gConstMskDate Then
         If mParam("DATE_TO") <> gConstMskDate And mParam("DATE_TO") <> mParam("DATE_FR") Then
            sHeader2 = "ตั้งแต่วันที่ " & ThaiLongDate(DateDMY2YMD(mParam("DATE_FR"))) & " ถึงวันที่ " & ThaiLongDate(DateDMY2YMD(mParam("DATE_TO")))
         Else
            sHeader2 = "ณ วันที่ " & ThaiLongDate(DateDMY2YMD(mParam("DATE_FR")))
         End If
      Else
         sHeader2 = "ตั้งแต่วันที่ 1 ตุลาคม " & val(mParam("BUDGET_YEAR")) - 1 & " ถึงวันที่ 30 กันยายน " & mParam("BUDGET_YEAR")
      End If
      
      sHeader3 = "รหัสบัญชี " & mParam("ACC_CODE") & " : " & mParam("ACC_NAME")
      Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<25|^50|>25;", fmtHeader2:="<25|^50|>25;", fmtHeader3:="<25|^50|>25;")

      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      Call .FreeLine
      
      strprint = "เงื่อนไข:  "
      If mParam("ORG_CODE_FR") <> gConstOrgFormat Then
         If mParam("ORG_CODE_FR") <> mParam("ORG_CODE_TO") Then
            strprint = strprint & " หน่วยงาน " & mParam("ORG_CODE_FR") & " ถึง " & mParam("ORG_CODE_TO")
         Else
            strprint = strprint & " หน่วยงาน " & mParam("ORG_CODE_FR") & "  " & mParam("ORG_NAME_FR")
         End If
      End If
                        
      strprint = strprint & "|"
      
      Call .AddTable("100|;", "", strprint, pcol())
      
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

Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim pcol() As Long
Dim tbdTemp As TableBorderSettings

Dim sTableHead As String
Dim strFormat As String

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub

   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = False

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   
   strprint = "วันที่ลงบัญชี|รหัส|ชื่อหน่วยงาน|เลขที่อ้างอิง" & vbCrLf & "การลงบัญชี|ประเภทรายการ|เลขที่เอกสาร|รายละเอียดการลงบัญชี|เดบิต|เครดิต|ยอดยกไป"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol, "")
   
BEFORE_EXIT:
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
Dim RowCount As Long
Dim pdata(0 To COL.C_COUNT) As String
Dim i As Long
Dim strprint As String
Dim pcol() As Long
Dim cls As clsPipeData

   GetData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_ID", mParam("ACC_ID")) Then GoTo BEFORE_EXIT
   
   If mParam("ORG_CODE_FR") <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", Unformat_Org(mParam("ORG_CODE_FR"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(mParam("ORG_CODE_TO"))) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("DATE_FR") <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DATE_FR", DateDMY2YMD(mParam("DATE_FR"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "DATE_TO", DateDMY2YMD(mParam("DATE_TO"))) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "A5_RepACCR538", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   mBfDate = ThaiLongDate(gSaSc.SASDGetValue(rcode, "BF_DATE"))
   mBfDrAmt = val(gSaSc.SASDGetValue(rcode, "BF_DR_AMT"))
   mBfCrAmt = val(gSaSc.SASDGetValue(rcode, "BF_CR_AMT"))
   mBBalanceAmt = val(gSaSc.SASDGetValue(rcode, "B_BALANCE_AMT"))
   mAccNatureFlag = gSaSc.SASDGetValue(rcode, "ACC_NATURE_FLAG")

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.C_JOURNAL_DATE, "JOURNAL_DATE")
   Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_JOURNAL_NO, "JOURNAL_NO")
   Call cls.SetValue(COL.C_DOC_TYPE, "DOC_TYPE")
   Call cls.SetValue(COL.C_REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.C_JOURNAL_DESC, "JOURNAL_DESCRIPTION")
   Call cls.SetValue(COL.C_DR_AMT, "DR_AMT")
   Call cls.SetValue(COL.C_CR_AMT, "CR_AMT")
   Call cls.SetValue(COL.C_YEAR_MONTH, "YEAR_MONTH")
   Call cls.SetValue(COL.C_YEAR_MONTH_TH, "YEAR_MONTH_TH")
   Call mArray.Init(COL.C_COUNT)
   
   For i = 0 To RowCount - 1
      pdata(COL.C_JOURNAL_DATE) = ThaiDate(cls.GetValue(COL.C_JOURNAL_DATE))
      pdata(COL.C_ORG_CODE) = cls.GetValue(COL.C_ORG_CODE)
      pdata(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pdata(COL.C_JOURNAL_NO) = cls.GetValue(COL.C_JOURNAL_NO)
      pdata(COL.C_DOC_TYPE) = cls.GetValue(COL.C_DOC_TYPE)
      pdata(COL.C_REF_DOC_NO) = cls.GetValue(COL.C_REF_DOC_NO)
      pdata(COL.C_JOURNAL_DESC) = cls.GetValue(COL.C_JOURNAL_DESC)
      pdata(COL.C_DR_AMT) = cls.GetValue(COL.C_DR_AMT)
      pdata(COL.C_CR_AMT) = cls.GetValue(COL.C_CR_AMT)
      pdata(COL.C_YEAR_MONTH) = cls.GetValue(COL.C_YEAR_MONTH)
      pdata(COL.C_YEAR_MONTH_TH) = cls.GetValue(COL.C_YEAR_MONTH_TH)
      mArray.Add pdata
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

Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strDetail As String
Dim dblAmt As String
Dim dblGFMISAmt As String
Dim dblTextHieght As Double
Dim dblTmpLine As Double
Dim dblTmpLine2 As Double

Dim sumDr As Double
Dim sumCr As Double
Dim accrAmt As Double
Dim totDr As Double
Dim totCr As Double
Dim totAccrAmt As Double
Dim oldYearMonth As String
Dim oldYearMonthTh As String
Dim bfDrAmt As Double
Dim bfCrAmt As Double
Dim balanceAmt As Double

   Operate = False
      With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      COLUMN_FORMAT = "^!7|^4|^12|^10|^10|^10|^17|^10|^10|^!10;"
      DETAIL_FORMAT = "^!7|^4|<12|<10|<10|<10|<17|>10|>10|>!10;"
      DETAIL_FORMAT_AMT = "^!0|^0|<0|<0|<0|<0|>70|>10|>10|>!10;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION

      Call GetData(errcode)
      
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 1
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll

      sumDr = 0
      sumCr = 0
      accrAmt = 0
      totDr = 0
      totCr = 0
      totAccrAmt = 0

      If Not mArray.ItemCount > 0 Then
'         .EndDoc
'         GoTo BEFORE_EXIT
      Else
         oldYearMonth = mArray(1, COL.C_YEAR_MONTH)
         oldYearMonthTh = mArray(1, COL.C_YEAR_MONTH_TH)
      End If

      mblnPrintDetailDone = False

      bfDrAmt = mBfDrAmt
      bfCrAmt = mBfCrAmt
      If bfDrAmt >= bfCrAmt Then
         balanceAmt = bfDrAmt - bfCrAmt
      Else
         balanceAmt = bfCrAmt - bfDrAmt
      End If

      .FontBold = True

      strDetail = "||||||ยอดยกมา ถึงวันที่ " & mBfDate & "|" & Format_Money(str(bfDrAmt), 2) & "|" & Format_Money(str(bfCrAmt), 2) & "|" & Format_Money(str(balanceAmt), 2) & ";"
      Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
      .StartTable
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT_AMT, 1, 10)
            Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 10)
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT_AMT, 1, 10)
      .EndTable

      balanceAmt = mBBalanceAmt

      For i = 1 To mArray.ItemCount
         If mArray(i, COL.C_YEAR_MONTH) <> oldYearMonth Then
               .FontBold = True

               If mAccNatureFlag = "D" Then
                  accrAmt = balanceAmt + (sumDr - sumCr)
               Else
                  accrAmt = balanceAmt + (sumCr - sumDr)
               End If

               strDetail = "||||||รวม " & oldYearMonthTh & "|" & Format_Money(str(sumDr), 2) & "|" & Format_Money(str(sumCr), 2) & _
                                     "|" & Format_Money(str(accrAmt), 2) & ";"
              
               Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
               .StartTable
                    Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT_AMT, 1, 10)
                    Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
                    Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 10)
                    Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT_AMT, 1, 10)
              .EndTable
                          
               totDr = totDr + sumDr
               totCr = totCr + sumCr
               balanceAmt = accrAmt
               sumDr = 0
               sumCr = 0
               
            End If
            
                .FontBold = False
                
               strDetail = mArray(i, COL.C_JOURNAL_DATE) & "|" & mArray(i, COL.C_ORG_CODE) & "|" & _
                                   mArray(i, COL.C_ORG_NAME) & "|" & mArray(i, COL.C_JOURNAL_NO) & "|" & _
                                   mArray(i, COL.C_DOC_TYPE) & "|" & mArray(i, COL.C_REF_DOC_NO) & "|" & _
                                   mArray(i, COL.C_JOURNAL_DESC) & "|" & Format_Money(mArray(i, COL.C_DR_AMT)) & "|" & _
                                   Format_Money(mArray(i, COL.C_CR_AMT)) & "|"
               
                  dblTextHieght = 0
                  Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHieght)
                  If mArray(i + 1, COL.C_YEAR_MONTH) <> mArray(i, COL.C_YEAR_MONTH) And (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) _
                     Or (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
                     .NewPage
                  End If

               Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0|0|0|0|0|0|1.11|0|0|0")
               oldYearMonth = mArray(i, COL.C_YEAR_MONTH)
               oldYearMonthTh = mArray(i, COL.C_YEAR_MONTH_TH)
               sumDr = sumDr + CDbl(mArray(i, COL.C_DR_AMT))
               sumCr = sumCr + CDbl(mArray(i, COL.C_CR_AMT))
            
            Next i
            
            mblnPrintDetailDone = True
            
            dblTmpLine = .currentY
            .FontBold = True
            If (sumDr - sumCr) <> 0 Then
               If mAccNatureFlag = "D" Then
                  accrAmt = balanceAmt + (sumDr - sumCr)
               Else
                  accrAmt = balanceAmt + (sumCr - sumDr)
               End If

               strDetail = "||||||รวม " & oldYearMonthTh & "|" & Format_Money(str(sumDr)) & "|" & Format_Money(str(sumCr)) & _
                                 "|" & Format_Money(str(accrAmt)) & ";"
               .StartTable
               Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT_AMT, 1, 10)
               Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
               Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 10)
               Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT_AMT, 1, 10)
               .EndTable
            End If

            totDr = totDr + sumDr
            totCr = totCr + sumCr
            If mAccNatureFlag = "D" Then
               totAccrAmt = mBBalanceAmt + (totDr - totCr)
            Else
               totAccrAmt = mBBalanceAmt + (totCr - totDr)
            End If

           strDetail = "||||||รวมทั้งสิ้น|" & Format_Money(str(totDr)) & "|" & Format_Money(str(totCr)) & _
                                 "|" & Format_Money(str(totAccrAmt)) & ";"
           .StartTable
                Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT_AMT, 1, 10)
                Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
                Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 10)
                Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT_AMT, 1, 10)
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
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function





