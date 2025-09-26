VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR210"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME As String = "รายงานทะเบียนสรุปรายได้ชดใช้ค่าเสียหาย"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT  As String
Private DETAIL_FORMAT_AMT  As String
Private DETAIL_FORMAT2 As String

Private mArray As CgrdArray
Private mArray_Detail As CgrdArray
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

Private i As Long
Private mTmpLine As Double
Private mDebtorId As String
Private mEndDocLine As Double

Private isLastPage As Boolean

Private Enum col
   C_DEBTOR_ID
   C_OWE_AMT
   C_START_PAY_DATE
   C_REMAIN_AMT
   C_ORG_FULLCODE
   C_FIRST_NAME
   C_OWE_DOC_NO
   C_INSTALMENT_DOC_NO
   C_DEBTOR_NAME
   C_ORG_NAME
   C_REC_DETAIL
   C_COUNT
End Enum

Private Enum COL_DETAIL
   C_ORG_NAME
   C_ORG_CODE
   C_FUND_CODE
   C_TITLE_NAME
   C_FIRST_NAME
   C_LAST_NAME
   C_RCP_NO
   C_RCP_DATE
   C_RCP_ID
   C_GF15_NO
   C_PAY_AMT
   C_BALANCE_AMT
   C_NAME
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

   Dim str As String
   
   mvsp.CancelPrintFile = Not isLastPage

   Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT_AMT, 1, 11)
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
      
         strPrint = "|รายงานทะเบียนสรุปลูกหนี้อุบัติเหตุ (ชดใช้ค่าเสียหาย)"
         strPrint = strPrint & "|วันที่พิมพ์: " & GetServerUserDate(True)
         Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
         
      .EndTable
            
      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      strPrint = "เงื่อนไข: ปีงบประมาณที่รับเงิน " & mParam("BUDGET_YEAR")
      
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
            
      If mParam("DEBTOR_NAME") <> "" Then
         strPrint = strPrint & " , ประเภทลูกหนี้ " & mParam("DEBTOR_TYPE") & ", ชื่อลูกหนี้ " & mParam("DEBTOR_NAME")
      End If
      
      If mParam("PAY_SEQ_NO_FROM") <> "" Then
         strPrint = strPrint & ", ตั้งแต่งวดที่ " & mParam("PAY_SEQ_NO_FROM") & " ถึง " & mParam("PAY_SEQ_NO_TO")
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

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = False
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 11)
   strPrint = "|หน่วยงาน|รหัส|ศูนย์ต้นทุน|รายชื่อ|เลขที่ / เล่มที่|วันที่ออก|เลขที่ GF15|จำนวนเงิน|คงเหลือ|หมายเหตุ"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol, "")
   strPrint = "|||||ใบเสร็จรับเงิน|ใบเสร็จรับเงิน||||"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 11)
   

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
   If Not SASDAddVar(gSaSc, pSASD, "JR_RCP_BG_YEAR", mParam("JR_RCP_BG_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", Unformat_Org(mParam("ORG_CODE_FROM"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(mParam("ORG_CODE_TO"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FAT_TYPE", mParam("FAT_TYPE")) Then GoTo BEFORE_EXIT
   
   If mParam("CARD_ID") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "CARD_ID", UnFormat_CardID(mParam("CARD_ID"))) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("PAY_SEQ_NO_FROM") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "PAY_SEQ_NO_FROM", mParam("PAY_SEQ_NO_FROM")) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAY_SEQ_NO_TO", mParam("PAY_SEQ_NO_TO")) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "A2_RepACCR210", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "REC_COUNT"))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, RowPipe, RowCount, col.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call mArray.Init(col.C_COUNT)
   Call mArray_Detail.Init(COL_DETAIL.C_COUNT)
   For i = 0 To RowCount - 1
      Call cls.SetValue(i, "RECORD")

      pdata(col.C_DEBTOR_ID) = cls.GetValue(i)
      pdata(col.C_OWE_AMT) = Format_Money(cls.GetValue(i))
      pdata(col.C_START_PAY_DATE) = ThaiDate(cls.GetValue(i))
      pdata(col.C_REMAIN_AMT) = Format_Money(cls.GetValue(i))
      pdata(col.C_ORG_FULLCODE) = cls.GetValue(i)
      pdata(col.C_FIRST_NAME) = cls.GetValue(i)
      pdata(col.C_OWE_DOC_NO) = cls.GetValue(i)
      pdata(col.C_INSTALMENT_DOC_NO) = cls.GetValue(i)
      pdata(col.C_DEBTOR_NAME) = cls.GetValue(i)
      pdata(col.C_ORG_NAME) = cls.GetValue(i)
      pdata(col.C_REC_DETAIL) = gSaSc.SASDGetValue(rcode, "REC_COUNT_2[" & i & "]")
      
      mArray.Add pdata
   Next i

   RowCount = val(gSaSc.SASDGetValue(rcode, "REC_COUNT_DETAIL"))
   If Not cls.Init(gSaSc, RowPipe, RowCount, COL_DETAIL.C_COUNT, rcode) Then GoTo BEFORE_EXIT

   For i = 0 To RowCount - 1
      Call cls.SetValue(i, "RECORD_2")

      pData2(COL_DETAIL.C_ORG_NAME) = cls.GetValue(i)
      pData2(COL_DETAIL.C_ORG_CODE) = ThaiDate(cls.GetValue(i))
      pData2(COL_DETAIL.C_FUND_CODE) = cls.GetValue(i)
      pData2(COL_DETAIL.C_TITLE_NAME) = cls.GetValue(i)
      pData2(COL_DETAIL.C_FIRST_NAME) = cls.GetValue(i)
      pData2(COL_DETAIL.C_LAST_NAME) = cls.GetValue(i)
      pData2(COL_DETAIL.C_RCP_NO) = cls.GetValue(i)
      pData2(COL_DETAIL.C_RCP_DATE) = ThaiDate(cls.GetValue(i))
      pData2(COL_DETAIL.C_RCP_ID) = cls.GetValue(i)
      pData2(COL_DETAIL.C_GF15_NO) = cls.GetValue(i)
      pData2(COL_DETAIL.C_PAY_AMT) = Format_Money(cls.GetValue(i))
      pData2(COL_DETAIL.C_BALANCE_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "BALANCE_AMT[" & i & "]"))
      
      pData2(COL_DETAIL.C_NAME) = FormatFullName(pData2(COL_DETAIL.C_TITLE_NAME), pData2(COL_DETAIL.C_FIRST_NAME), pData2(COL_DETAIL.C_LAST_NAME))
            
      mArray_Detail.Add pData2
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

   Dim j As Long
   Dim lngDetailCount As Long

   Dim strDetail As String
   Dim strrRemark As String
   Dim dblTmpLine As Double
   Dim dblTmpLine2 As Double
   Dim sData() As String
   Dim dblAmt As Double
   Dim dblBalanceAmt As Double
   Dim remainAmt As Double
   Dim rowSpanCount As Long
   Dim debtorName As String
   Dim tblBorder As Integer

   Operate = False
   With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = "^!0|<16|^4|^8|<13|^10|^8|^7|>9|>9|<!16;"
      DETAIL_FORMAT_AMT = "^!0|^0|^0|^0|^0|^0|^0|>66|>9|>9|<!16;"
      DETAIL_FORMAT2 = "!^0|^0|^0|^0|^0|^0|^0|^0|>75|>9|!<16;"
      COLUMN_FORMAT = "^!0|^16|^4|^8|^13|^10|^8|^7|^9|^9|^!16;"
      COLUMN_FORMAT2 = "^!0|^16|^4|^8|^13|^10|^8|^7|^9|^9|^!16;"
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
      .TableBorder = tbColumns
      
      lngDetailCount = 1
      debtorName = ""
      strDetail = ""
      
      For i = 1 To mArray.ItemCount
         dblAmt = 0
         dblBalanceAmt = 0
         remainAmt = CDbl(Unformat_Money(mArray(i, col.C_REMAIN_AMT)))
         debtorName = mArray(i, col.C_DEBTOR_NAME) & " (ลูกหนี้ของหน่วยงาน: " & mArray(i, col.C_ORG_FULLCODE) & ": " & mArray(i, col.C_ORG_NAME) & ")"
         strDetail = ""
         
         mTmpLine = .currentY
         .FontBold = True
'         strDetail = "|||||||" & "" & "|ยอดยกมา|" & mArray(i, col.C_REMAIN_AMT) & "|"
'         strDetail = strDetail & "ชดใช้กรณีอุบัติเหตุ จำนวน " & mArray(i, col.C_OWE_AMT) & " บาท เริ่ม " & ThaiShortDate(DateDMY2YMD(mArray(i, col.C_START_PAY_DATE)))
'         strDetail = strDetail & " อ้างอิงหนังสือรับสภาพหนี้เลขที่ " & mArray(i, col.C_OWE_DOC_NO)
'
'         If mArray(i, col.C_INSTALMENT_DOC_NO) <> "" Then
'            strDetail = strDetail & " สัญญาผ่อนชำระเลขที่ " & mArray(i, col.C_INSTALMENT_DOC_NO)
'         End If
'
'         Call CalText(mvsp, DETAIL_FORMAT2, strDetail, 4, sData)
'         rowSpanCount = UBound(sData)
         
         strDetail = "|||||||" & debtorName & "|ยอดยกมา|" & mArray(i, col.C_REMAIN_AMT) & "|"
         Call .AddTable_MAdj("!^0|^0|^0|^0|^0|^0|^0|>66|>9|>9|!<16;", strDetail, pcol, "0|0|0|0|0|0|0|0|0|0|0.95")
         .FontBold = False
         Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT2, 1, 10)

         
         If val(mArray(i, col.C_REC_DETAIL)) <> 0 Then
            For j = 1 To val(mArray(i, col.C_REC_DETAIL))
               If j = 1 Then 'Or (j = val(mArray(i, col.C_REC_DETAIL)) And val(mArray(i, col.C_REC_DETAIL)) < UBound(sData)) Then
                  strDetail = "||||||||||"
                  dblTmpLine = .currentY
'                  If UBound(sData) > val(mArray(i, col.C_REC_DETAIL)) Then
'                     .TableBorder = tbAll
'                  End If
                  .currentY = mTmpLine
                  .FontBold = True
                         
                  strDetail = strDetail & "ชดใช้กรณีอุบัติเหตุ จำนวน " & mArray(i, col.C_OWE_AMT) & " บาท"
                  If mParam("FAT_TYPE") = "I" Then
                        strDetail = strDetail & " เริ่ม " & ThaiShortDate(DateDMY2YMD(mArray(i, col.C_START_PAY_DATE)))
                  End If
                  
                  strDetail = strDetail & " อ้างอิงหนังสือรับสภาพหนี้เลขที่ " & mArray(i, col.C_OWE_DOC_NO)
                         
                  If mArray(i, col.C_INSTALMENT_DOC_NO) <> "" Then
                     strDetail = strDetail & " สัญญาผ่อนชำระเลขที่ " & mArray(i, col.C_INSTALMENT_DOC_NO)
                  End If
                                     
                  Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "0|0|0|0|0|0|0|0|0|0|0.95")
                  dblTmpLine2 = .currentY
                  .currentY = dblTmpLine
                  .FontBold = False
                  .TableBorder = tbColumns
                                           
               End If
                      
               strDetail = "|" & mArray_Detail(lngDetailCount, COL_DETAIL.C_ORG_NAME) & "|" & mArray_Detail(lngDetailCount, COL_DETAIL.C_ORG_CODE) & "|" & _
                  mArray_Detail(lngDetailCount, COL_DETAIL.C_FUND_CODE) & "|" & mArray_Detail(lngDetailCount, COL_DETAIL.C_NAME) & "|" & _
                  mArray_Detail(lngDetailCount, COL_DETAIL.C_RCP_NO) & "|" & mArray_Detail(lngDetailCount, COL_DETAIL.C_RCP_DATE) & "|" & _
                  mArray_Detail(lngDetailCount, COL_DETAIL.C_GF15_NO) & "|" & _
                  mArray_Detail(lngDetailCount, COL_DETAIL.C_PAY_AMT) & "|" & mArray_Detail(lngDetailCount, COL_DETAIL.C_BALANCE_AMT) & "|"
               
               Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
               Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 1, 10)
         
               dblAmt = dblAmt + CDbl(Unformat_Money(mArray_Detail(lngDetailCount, COL_DETAIL.C_PAY_AMT)))
               dblBalanceAmt = dblBalanceAmt + CDbl(Unformat_Money(mArray_Detail(lngDetailCount, COL_DETAIL.C_BALANCE_AMT)))
                  
               lngDetailCount = lngDetailCount + 1
               rowSpanCount = rowSpanCount - 1
            Next j
            
         Else
            dblTmpLine = .currentY
'            If UBound(sData) > val(mArray(i, col.C_REC_DETAIL)) Then
'               .TableBorder = tbAll
'            End If
            .currentY = mTmpLine
            .FontBold = True
                     
            strDetail = strDetail & "ชดใช้กรณีอุบัติเหตุ จำนวน " & mArray(i, col.C_OWE_AMT) & " บาท เริ่ม " & ThaiShortDate(DateDMY2YMD(mArray(i, col.C_START_PAY_DATE)))
            strDetail = strDetail & " อ้างอิงหนังสือรับสภาพหนี้เลขที่ " & mArray(i, col.C_OWE_DOC_NO)
                     
            If mArray(i, col.C_INSTALMENT_DOC_NO) <> "" Then
               strDetail = strDetail & " สัญญาผ่อนชำระเลขที่ " & mArray(i, col.C_INSTALMENT_DOC_NO)
            End If
                                 
            Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "0|0|0|0|0|0|0|0|0|0|0.95")
            dblTmpLine2 = .currentY
            .currentY = dblTmpLine
            .FontBold = False
            .TableBorder = tbColumns
         End If
            
         .StartTable
         remainAmt = remainAmt - dblAmt
         strDetail = "|||||||รวมทั้งสิ้น|" & Format_Money(str(dblAmt)) & "|" & Format_Money(str(remainAmt)) & "|"
         Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
         Call .TableCell(True, tcFontBold, 1, 8, 1, 10)
         .EndTable
         mEndDocLine = .currentY
         
         If .currentY < dblTmpLine2 Then
            .currentY = dblTmpLine2
            Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT2, 1, 11)
            .currentY = mTmpLine
         End If
         
         If i <> mArray.ItemCount Then
            .NewPage
         End If
      Next i
         
      i = i - 1
         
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

