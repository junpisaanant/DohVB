VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR502"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME As String = "รายงานแบบ EF4 (สรุปใบนำฝากธนาคาร)"
Private Const C_ORIENTATION = orPortrait

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String
Private FOOTER_FORMAT As String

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
Dim strprint As String
Dim pcol() As Long
Dim OldEQTypeCode As String
Dim OldRentCode As String

Dim CurrentSeqName As String

Private Enum COL
   C_ORG_CODE
   C_ORG_NAME
   C_SEQ_NO
   C_BUDGET_YEAR
   C_JOURNAL_DATE
   C_JOURNAL_NO
   C_PAY_AMT
   C_TAX_AMT
   C_DUES_AMT
   C_BOOK_BANK_NAME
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

Private Function clsReport_ExcelPrint(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errCode As Long) As Boolean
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

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   If Not Operate(errCode) Then
      Previews = False
   Else
      Previews = True
   End If


   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mvsp_EndPage()
On Error GoTo ErrHandle


'      Call PrintFooterGlobal(mvsp, SCREEN_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mvsp_NewPage()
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
         Call .AddTable(HEAD_FORMAT, "", "|" & EF_HEADER & "||แบบ EF4", pcol())
         Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 4)
      .EndTable
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!88|^!12|;", 2, 2)
      
      strDate = "วันที่พิมพ์ : " & GetServerUserDate(True)
      .StartTable
        HEAD_FORMAT = "<25|^50|>25;"
        'Call .AddTable(HEAD_FORMAT, "", "|แบบสรุปใบนำฝากธนาคาร|", pcol())
        Call .AddTable_MAdj(HEAD_FORMAT, "|แบบสรุปใบนำฝากธนาคาร|" & strDate & ";", pcol(), "0|0|1.6|;")
        
        Call .TableCell(False, tcFontBold, 1, 3)
        Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
        Call .TableCell(taRightMiddle, tcAlign, 1, 3)
      .EndTable

      Call .FreeLine

      Call PrintHeader

      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold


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

Dim i As Long

Dim dblTmpCurY As Double
   If Not mblnPrintHeader Then Exit Sub


   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbNone
   
   HEAD_FORMAT = "<5|<8|^45|>12|^30;"
   strprint = "|หน่วยงาน|" & mParam("ORG_NAME") & "|รหัสหน่วยงาน|" & Mid$(mParam("ORG_CODE"), 1, 3)
   Call mvsp.AddTable_MAdj(HEAD_FORMAT, strprint, pcol, "")
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 3)
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 5)
   strprint = "|งวดที่|" & CurrentSeqName & "|ปีงบประมาณ|" & mParam("BUDGET_YEAR")
   Call mvsp.AddTable_MAdj(HEAD_FORMAT, strprint, pcol, "")
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 3)
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 5)

   strprint = "|บัญชี|" & mParam("BOOK_BANK_TYPE_NAME") & "||"
   Call mvsp.AddTable_MAdj(HEAD_FORMAT, strprint, pcol, "")
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 3)

   mvsp.FreeLine
   
   mvsp.TableBorder = tbColumns
   
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 6)
   dblTmpCurY = mvsp.currentY
   strprint = "วัน, เดือน, ปี|(EF3)|เลขที่คลังรับ|จำนวนเงิน|ภาษี|หมายเหตุ"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol, "")
   strprint = "|เลขที่ใบนำฝากธนาคาร|||หัก ณ ที่จ่าย|"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 6)
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 1, dblTmpCurY, mvsp.currentY)
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim rowCount As Long
Dim pData(0 To COL.C_COUNT) As String
Dim i As Long
Dim strprint As String
Dim pcol() As Long
Dim cls As clsPipeData

   GetData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEQ_NO_FR", mParam("SEQ_NO_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEQ_NO_TO", mParam("SEQ_NO_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_TYPE", mParam("BOOK_BANK_TYPE")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_RepACCR502", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = val(gSaSc.SASDGetValue(rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_SEQ_NO, "SEQ_NO")
   Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.C_JOURNAL_DATE, "JOURNAL_DATE")
   Call cls.SetValue(COL.C_JOURNAL_NO, "JOURNAL_NO")
   Call cls.SetValue(COL.C_PAY_AMT, "JOURNAL_AMT")
   Call cls.SetValue(COL.C_TAX_AMT, "TAX_AMT")
   Call cls.SetValue(COL.C_DUES_AMT, "DUES_AMT")
   Call cls.SetValue(COL.C_BOOK_BANK_NAME, "BOOK_BANK_NAME")

   Call mArray.Init(COL.C_COUNT)
   For i = 0 To rowCount - 1
      pData(COL.C_ORG_CODE) = cls.GetValue(COL.C_ORG_CODE)
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pData(COL.C_SEQ_NO) = cls.GetValue(COL.C_SEQ_NO)
      pData(COL.C_BUDGET_YEAR) = cls.GetValue(COL.C_BUDGET_YEAR)
      pData(COL.C_JOURNAL_DATE) = ThaiShortDate2(cls.GetValue(COL.C_JOURNAL_DATE))
      pData(COL.C_JOURNAL_NO) = cls.GetValue(COL.C_JOURNAL_NO)
      pData(COL.C_PAY_AMT) = Format_Money(cls.GetValue(COL.C_PAY_AMT))
      pData(COL.C_TAX_AMT) = Format_Money(cls.GetValue(COL.C_TAX_AMT))
      pData(COL.C_DUES_AMT) = Format_Money(cls.GetValue(COL.C_DUES_AMT))
      pData(COL.C_BOOK_BANK_NAME) = cls.GetValue(COL.C_BOOK_BANK_NAME)

      mArray.Add pData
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

Private Function Operate(errCode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim i  As Long
   Dim bEndPage  As Boolean
   Dim dblTextHieght As Double
   Dim dblAmt  As Double
   Dim dblTaxAmt  As Double
   Dim strDetail  As String

   Dim j  As Long
   Dim seqCount  As Long

   Operate = False
   With mvsp
      HEAD_FORMAT = "<5|<5|^50|<10|^30;"
      DETAIL_FORMAT = "^10|^16|<16|>14|>12|<32;"
      COLUMN_FORMAT = "^10|^16|^16|^14|^12|^!32;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION

      Call GetData(errCode)

      '/////////////////////////////////StartDoc//////////////////////////////////////

      CurrentSeqName = DecodeSEQNo(mParam("SEQ_NO_FR"))

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If

      For i = 1 To mArray.ItemCount
      
         CurrentSeqName = DecodeSEQNo(mArray(i, COL.C_SEQ_NO))
         If i > 1 Then .NewPage
         
         dblAmt = 0
         seqCount = 0
         
         .TableBorder = tbAll
         .FontBold = G_FONTBOLDDETAIL
         
         For j = 1 To mArray.ItemCount
            
            If mArray(i, COL.C_SEQ_NO) = mArray(j, COL.C_SEQ_NO) Then
               
               strDetail = mArray(j, COL.C_JOURNAL_DATE) & "|" & _
                                    mArray(j, COL.C_JOURNAL_NO) & "||" & _
                                    mArray(j, COL.C_PAY_AMT) & "|" & _
                                    mArray(j, COL.C_TAX_AMT) & "|" & _
                                    mArray(j, COL.C_BOOK_BANK_NAME)

               Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
                  
               dblAmt = dblAmt + CDbl(Unformat_Money(mArray(j, COL.C_PAY_AMT)))
               dblTaxAmt = dblTaxAmt + CDbl(Unformat_Money(mArray(j, COL.C_TAX_AMT)))
            
               seqCount = seqCount + 1
               
            End If
         
         Next j
         
         i = i + seqCount
         
         .FontBold = G_FONTBOLDTOP
         strDetail = "||รวม|" & Format_Money(str(dblAmt)) & "|" & Format_Money(str(dblTaxAmt)) & "|"
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
         .currentY = .currentY + 100
         Call DrawUnderline(mvsp, "D", DETAIL_FORMAT, 4)
         Call DrawUnderline(mvsp, "D", DETAIL_FORMAT, 5)
         .currentY = .currentY - 100
        
         dblTextHieght = 0
         
         strDetail = "|||||;"
         Call CalTable(mvsp, pcol, DETAIL_FORMAT, strDetail, dblTextHieght)
         Do While (.currentY + (dblTextHieght * 2)) < (.PageHeight - .MarginBottom - (dblTextHieght * 4))
            Call .AddTable(DETAIL_FORMAT, "", strDetail, pcol)
         Loop
      
         .FreeLine
         .TableBorder = tbNone
         
         FOOTER_FORMAT = "^10|>10|^29|>12|^29|^10;"
         strDetail = "|ผู้จัดทำ||ผู้ตรวจสอบ||"
         Call .AddTable_MAdj(FOOTER_FORMAT, strDetail, pcol, "")
         Call DrawUnderline(mvsp, "S", FOOTER_FORMAT, 3)
         Call DrawUnderline(mvsp, "S", FOOTER_FORMAT, 5)
      Next i
      
      .EndDoc
      
   End With

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

