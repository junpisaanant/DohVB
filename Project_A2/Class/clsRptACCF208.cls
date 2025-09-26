VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCF208"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False


Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME = "งานเงินทุนหมุนเวียนค่าเช่าเครื่องจักรกลของกรมทางหลวง"
Private Const SCREEN_ID = "ACCF208"
Private Const C_ORIENTATION = orPortrait

Private Const RECIEPT_COPY As String = "สำเนา"
Private Const RECIEPT_TYPE_NORMAL As String = "N"
Private Const RECIEPT_TYPE_COPY As String = "C"
Private Const RECIEPT_TYPE_CANCEL As String = "A"
Private Const RECIEPT_DESC_FREELINE As Integer = 5
Private Const MIN_ROW_BEF_SIGN As Integer = 2
Private Const BOTTOM_ADJUST As Double = 200

Private Type F209Type
   rcpNo As String
   orgFullName As String
   orgAddrNO As String
   orgAddrMoo As String
   orgAddrBuilding As String
   orgaddrRoad As String
   orgAddrTumbom As String
   orgaddrAmPhur As String
   orgAddrPostCode As String
   orgProvinceName As String
   orgProvinceCode As String
   orgFullAddr As String
   orgTaxId As String
   day As String
   month As String
   year As String
   dispenserName As String
   rcpDesc As String
   rcpAmt As String
   rcpVatAmt As String
   totalRcpAmt As String
   PayType As String
   bankNameTh As String
   rcChequeBranch As String
   rvChequeNo As String
   rvChequeDate As String
   payeeName As String
   payeePos As String
   headName As String
   headPos As String
   status As String
   printFlag As String
   bookBankNo As String
End Type

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private MODULE_NAME As String
Private mF2096Data As F209Type
Private mStartY As Double
Private mReceiptType As String
Dim strPrint As String
Dim pcol() As Long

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

       'Call PrintFooterGlobal(mvsp, SCREEN_ID)
   With mvsp
      Call mvsp.DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight + 200, .currentY)
      Call mvsp.DrawLine(.PageWidth - .MarginRight + 200, mStartY, .PageWidth - .MarginRight + 200, .currentY)
      Call mvsp.DrawLine(.MarginLeft, mStartY, .MarginLeft, .currentY)
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub OnMvspNewPage()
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
   Dim picLeftPos As Double
   Dim picTopPos As Double
   Dim picSize As Double
   With mvsp
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
            
      ' ======= Default Report Head  ================
      
      picSize = (.PageWidth - .MarginLeft - .MarginRight) / 4
      picLeftPos = ((.PageWidth - .MarginLeft - .MarginRight - picSize) / 2) + .MarginLeft
      picTopPos = ((.PageHeight - .MarginTop - .MarginBottom - picSize) / 2) + 200
      If mReceiptType = RECIEPT_TYPE_COPY Then
         Call .DrawPicture(LoadResPicture("COPY_RC", vbResBitmap), picLeftPos, picTopPos, picSize, picSize)
      ElseIf mReceiptType = RECIEPT_TYPE_CANCEL Then
         Call .DrawPicture(LoadResPicture("CANCEL_RC", vbResBitmap), picLeftPos, picTopPos, picSize, picSize)
      End If
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP
      
      HEAD_FORMAT = ">1|^98|<1;"
      .FontSize = 20
      mStartY = .currentY
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight + 200, .currentY)
      .FontSize = G_FONTSIZEHEADER
      .FreeLine
      .FontSize = 20
      If mReceiptType = RECIEPT_TYPE_COPY Then
         Call .AddTable(HEAD_FORMAT, "", "|" & RECIEPT_COPY & "|", pcol())
      Else
         .FreeLine
      End If
      
      Call .AddTable(HEAD_FORMAT, "", "|" & EF_HEADER & "|", pcol())
      .FreeLine
      
      Call mvsp.DrawPicture(LoadResPicture("KRUT", vbResBitmap), 5175, .currentY, 1400, 1700)
      
      
      .FontSize = 12
      Call .AddTable(">100|", "", "กรมทางหลวง|", pcol())
      Call .AddTable(">100|", "", "ง. 2 - 44|", pcol())

      Call .FreeLine
      Call .FreeLine
      Call .FreeLine
      Call .FreeLine

      .FontSize = 30
      Call .AddTable(HEAD_FORMAT, "", "|ใบเสร็จรับเงิน|", pcol())
      
      .FontSize = 14
      .StartTable
         Call .AddTable("<5|<6|^10|>59|^20;", "", "|เล่มที่|" & mParam("BUDGET_YEAR") & "|เลขที่|" & mF2096Data.rcpNo, pcol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(False, tcFontBold, 1, 5)
      .EndTable
      
      Call DrawDotLine(mvsp, "<5|<6|<10|>59|^20;", 3, 3)
      Call DrawDotLine(mvsp, "<5|<6|<10|>59|^20;", 5, 5)
      
      If StrToDbl(mF2096Data.rcpVatAmt) > 0 Then
         .StartTable
            Call .AddTable(">80|^20;", "", "เลขประจำตัวผู้เสียภาษี|" & Format_TaxId(mF2096Data.orgTaxId), pcol())
            Call .TableCell(False, tcFontBold, 1, 2)
         .EndTable
      End If
      
      Call DrawDotLine(mvsp, ">80|^20;", 2, 2)
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

   
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnMvspNewPage")
   err.Raise gErrhandler.LastErrNo, "OnMvspNewPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   
   Call OnMvspNewPage
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pcol() As Long
Dim sAddr As OrgAddressType
   GetData = False
   
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", mParam("RCP_NO")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_RepACCF208", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   With mF2096Data
      .rcpNo = gSaSc.SASDGetValue(rcode, "RCP_NO")
      .orgTaxId = gSaSc.SASDGetValue(rcode, "ORG_TAX_ID")
      .orgFullName = gSaSc.SASDGetValue(rcode, "ORG_FULLNAME")
      .orgAddrNO = gSaSc.SASDGetValue(rcode, "ORG_ADDR_NO")
      .orgAddrMoo = gSaSc.SASDGetValue(rcode, "ORG_ADDR_MOO")
      .orgAddrBuilding = gSaSc.SASDGetValue(rcode, "ORG_ADDR_BUILDING")
      .orgaddrRoad = gSaSc.SASDGetValue(rcode, "ORG_ADDR_ROAD")
      .orgAddrTumbom = gSaSc.SASDGetValue(rcode, "ORG_ADDR_TUMBON")
      .orgaddrAmPhur = gSaSc.SASDGetValue(rcode, "ORG_ADDR_AMPHUR")
      .orgAddrPostCode = gSaSc.SASDGetValue(rcode, "ORG_ADDR_POSTCODE")
      .orgProvinceName = gSaSc.SASDGetValue(rcode, "ORG_PRV_NAME")
      .orgProvinceCode = gSaSc.SASDGetValue(rcode, "ORG_PRV_CODE")
      .day = gSaSc.SASDGetValue(rcode, "DAY")
      .month = gSaSc.SASDGetValue(rcode, "MONTH")
      .year = gSaSc.SASDGetValue(rcode, "YEAR")
      .dispenserName = gSaSc.SASDGetValue(rcode, "DISPENSER_NAME")
      .rcpDesc = gSaSc.SASDGetValue(rcode, "RCP_DESC")
      .rcpAmt = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_AMT"))
      .rcpVatAmt = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_VAT_AMT"))
      .totalRcpAmt = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_TOTAL_AMT"))
      .PayType = gSaSc.SASDGetValue(rcode, "PAY_TYPE")
      .bankNameTh = gSaSc.SASDGetValue(rcode, "BANK_NAME_TH")
      .rcChequeBranch = gSaSc.SASDGetValue(rcode, "RV_CHEQUE_BRANCH")
      .rvChequeNo = gSaSc.SASDGetValue(rcode, "RV_CHEQUE_NO")
      .rvChequeDate = ThaiDate(gSaSc.SASDGetValue(rcode, "RV_CHEQUE_DATE"))
      .payeeName = gSaSc.SASDGetValue(rcode, "PAYEE_NAME")
      .payeePos = gSaSc.SASDGetValue(rcode, "PAYEE_POS")
      .headName = gSaSc.SASDGetValue(rcode, "HEAD_NAME")
      .headPos = gSaSc.SASDGetValue(rcode, "HEAD_POS")
      .status = gSaSc.SASDGetValue(rcode, "STATUS")
      .printFlag = gSaSc.SASDGetValue(rcode, "PRINT_FLAG")
      .bookBankNo = gSaSc.SASDGetValue(rcode, "BOOK_BANK_NO")
   End With

   With sAddr
      .addrAmphur = mF2096Data.orgaddrAmPhur
      .addrBuilding = mF2096Data.orgAddrBuilding
      .addrMoo = mF2096Data.orgAddrMoo
      .addrNo = mF2096Data.orgAddrNO
      .addrPostCode = mF2096Data.orgAddrPostCode
      .addrPrvCode = mF2096Data.orgProvinceCode
      .addrPrvName = mF2096Data.orgProvinceName
      .addrRoad = mF2096Data.orgaddrRoad
      .addrTumbon = mF2096Data.orgAddrTumbom
      mF2096Data.orgFullAddr = Format_Address(sAddr, SHORT_ADDR)
   End With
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
   Dim strFormat As String
   Dim pData() As String
   Dim row As Long
   Dim i As Double
   Dim tmpY1 As Double
   Dim tmpY2 As Double
   Dim txtHiPerLine As Double

   Operate = False
   With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = "<50|^10|>18|^4|>18;"
      COLUMN_FORMAT = "<50|^10|^20|^20;"
      
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      
      If Not GetData(errcode) Then Exit Function
      
      If mF2096Data.status = STATUS_NORMAL Then
         If mF2096Data.printFlag = FLAG_N Then
            mReceiptType = RECIEPT_TYPE_NORMAL
         Else
            mReceiptType = RECIEPT_TYPE_COPY
         End If
      Else
         mReceiptType = RECIEPT_TYPE_CANCEL
      End If
      
      .StartDoc (True)
   
      If mF2096Data.status = STATUS_NORMAL Then
         If mF2096Data.printFlag = FLAG_N Then
            mReceiptType = RECIEPT_TYPE_NORMAL
            Call PrintReport
            
            mReceiptType = RECIEPT_TYPE_COPY
            .NewPage
            Call PrintReport
         Else
            mReceiptType = RECIEPT_TYPE_COPY
            Call PrintReport
         End If
      Else
         mReceiptType = RECIEPT_TYPE_CANCEL
         Call PrintReport
      End If
   
      .EndDoc
   End With

   Operate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintReport()
On Error GoTo ErrHandle
   Dim strFormat As String
   Dim strPrint As String
   Dim Wingdings2  As String
   Dim CHK  As String
   Dim pData() As String
   Dim i As Double
   Dim j As Long
   Dim tmpY1 As Double
   Dim tmpY2 As Double
   Dim dTxtH As Double
   Dim dTxt1RowH As Double
   Dim penStyleTmp As PenStyleSettings
   
   Wingdings2 = "Wingdings 2"
   CHK = "P"

   With mvsp
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL + 2
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbNone
      .FreeLine
      
      strFormat = "<15|<10|<75;"
      strPrint = "|ที่ทำการ| " & mF2096Data.orgFullName & ";"
      Call CalText_MAdj(mvsp, strFormat, strPrint, 3, "0|0|0.98", pData, True)
      
      For j = 0 To UBound(pData)
         If j = 0 Then
            .StartTable
               strPrint = "|ที่ทำการ|" & pData(j) & ";"
               Call .AddTable_MAdj(strFormat, strPrint, pcol, "0|0|100")
               Call .TableCell(True, tcFontBold, j + 1, 2)
               Call .TableCell(18, tcFontSize, j + 1, 2)
               Call .TableCell(taLeftBottom, tcAlign, j + 1, 3)
            .EndTable
         Else
            strPrint = "||" & pData(j) & ";"
            Call .AddTable_MAdj(strFormat, strPrint, pcol, "0|0|100")
         End If
         
         penStyleTmp = .penStyle
         Call DrawDotLine(mvsp, strFormat, 3, 3)
         .penStyle = penStyleTmp
      Next j

      strFormat = ">15|<5|^10|^7|^18|^10|^10|<25;"
      strPrint = "|วันที่|" & val(mF2096Data.day) & "|เดือน|" & LongMonthTH(mF2096Data.month) & "|พุทธศักราช|" & mF2096Data.year & "|;"
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      Call DrawDotLine(mvsp, strFormat, 3, 3)
      Call DrawDotLine(mvsp, strFormat, 5, 5)
      Call DrawDotLine(mvsp, strFormat, 7, 7)
       
       
      strFormat = "5>|<95;"
      strPrint = "|ได้รับเงินจาก" & Space$(5) & mF2096Data.dispenserName & ";"
      Call CalText_MAdj(mvsp, strFormat, strPrint, 2, "0|0.98", pData, True)
      
      For j = 0 To UBound(pData)
         strPrint = "|" & pData(j) & ";"
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "0|100")
         If j = 0 Then
            penStyleTmp = .penStyle
            .penStyle = psDot
            i = .MarginLeft + ((.PageWidth - .MarginLeft - .MarginRight) * 5 / (5 + 95)) + mvsp.VSPrinterObj.TextWidth("ได้รับเงินจาก" & Space$(5))
            Call .DrawLine(i, .currentY - 100, .PageWidth - .MarginRight, .currentY - 100)
            .penStyle = penStyleTmp
         Else
            penStyleTmp = .penStyle
            Call DrawDotLine(mvsp, strFormat, 2, 2)
            .penStyle = penStyleTmp
         End If
      Next j
      
      strFormat = "5>|<95;"
      strPrint = "|ชำระค่า" & Space$(5) & mF2096Data.rcpDesc & ";"
      Call CalText_MAdj(mvsp, strFormat, strPrint, 2, "0|0.98", pData, True)
      
      For j = 0 To UBound(pData)
         strPrint = "|" & pData(j) & ";"
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "0|100")
         If j = 0 Then
            penStyleTmp = .penStyle
            .penStyle = psDot
            i = .MarginLeft + ((.PageWidth - .MarginLeft - .MarginRight) * 5 / (5 + 95)) + mvsp.VSPrinterObj.TextWidth("ชำระค่า" & Space$(5))
            Call .DrawLine(i, .currentY - 100, .PageWidth - .MarginRight, .currentY - 100)
            .penStyle = penStyleTmp
         Else
            penStyleTmp = .penStyle
            Call DrawDotLine(mvsp, strFormat, 2, 2)
            .penStyle = penStyleTmp
         End If
      Next j
      
      While (j < RECIEPT_DESC_FREELINE)
         strPrint = "|;"
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "0|0")
         penStyleTmp = .penStyle
         Call DrawDotLine(mvsp, strFormat, 2, 2)
         .penStyle = penStyleTmp
         
         j = j + 1
      Wend
      
      If StrToDbl(mF2096Data.rcpVatAmt) > 0 Then
         strFormat = "5>|<25|^30|<40;"
         Call .AddTable_MAdj(strFormat, "|จำนวนเงินไม่รวมภาษีมูลค่าเพิ่ม| " & mF2096Data.rcpAmt & "|บาท;", pcol, "")
      Else
         strFormat = "5>|<15|^30|<50;"
         Call .AddTable_MAdj(strFormat, "|เป็นจำนวนเงิน| " & mF2096Data.rcpAmt & "|บาท;", pcol, "")
      End If
      Call DrawDotLine(mvsp, strFormat, 3, 3)
      
      
      If StrToDbl(mF2096Data.rcpVatAmt) > 0 Then
         Call .AddTable_MAdj(strFormat, "|ภาษีมูลค่าเพิ่ม| " & mF2096Data.rcpVatAmt & "|บาท;", pcol, "")
         Call DrawDotLine(mvsp, strFormat, 3, 3)
         Call .AddTable_MAdj(strFormat, "|รวมทั้งสิ้น| " & mF2096Data.totalRcpAmt & "|บาท;", pcol, "")
         Call DrawDotLine(mvsp, strFormat, 3, 3)
      End If
      If StrToDbl(mF2096Data.rcpVatAmt) > 0 Then
        strFormat = "5>|<25|<70|<0;"
      Else
        strFormat = "5>|<15|<75|<5;"
      End If
      
      .StartTable
         Call .AddTable_MAdj(strFormat, "|เงินบาท| (   " & ConvertBathtoString(StrToDbl(mF2096Data.totalRcpAmt)) & "   )|;", pcol, "")
         Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 3, 1, 3)
      .EndTable
      
      Call .FreeLine
'CS = เงินสด
'CQ = เช็ค
'TF= เช็ค - เงินโอน
'BO = โอนเงิน
      Call .AddTable_MAdj("<5|<95;", "|ชำระด้วย;", pcol, "")
      
      .StartTable
         Call .AddTable_MAdj("7>|^1|^2|^1|^1|<10|<73;", "|(|" & IIf(mF2096Data.PayType = "CS", CHK, "") & "|)||เงินสด|;", pcol, "")
         Call .TableCell(Wingdings2, tcFontName, 1, 3)
      .EndTable
      
'      strPrint = "|(|" & IIf(mF2096Data.PayType = "CS", "", CHK) & "|)||เช็คธนาคาร|" & mF2096Data.bankNameTh & "|เลขที่|" & mF2096Data.rvChequeNo & "|ลงวันที่|" & mF2096Data.rvChequeDate & ";"
'      strFormat = "7>|^1|^2|^1|^1|<10|^25|^7|^16|^7|^18;"
'      .StartTable
'         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
'         Call .TableCell(Wingdings2, tcFontName, 1, 3)
'      .EndTable
'      Call DrawDotLine(mvsp, strFormat, 7, 7)
'      Call DrawDotLine(mvsp, strFormat, 9, 9)
'      Call DrawDotLine(mvsp, strFormat, 11, 11)

      If mF2096Data.PayType = "CQ" Or mF2096Data.PayType = "TF" Then
         If mF2096Data.PayType = "TF" Then
              strPrint = "|(|" & IIf(mF2096Data.PayType = "TF", CHK, "") & "|)||เช็คธนาคาร|" & mF2096Data.bankNameTh & "|เลขที่|" & Format_BookBankNo(mF2096Data.bookBankNo) & ";"
         Else
              strPrint = "|(|" & IIf(mF2096Data.PayType = "CQ", CHK, "") & "|)||เช็คธนาคาร|" & mF2096Data.bankNameTh & "|เลขที่|" & mF2096Data.rvChequeNo & ";"
         End If
      Else
         strPrint = "|(|" & IIf(mF2096Data.PayType = "CQ", CHK, "") & "|)||เช็คธนาคาร||เลขที่|;"
      End If
      
      strFormat = "7>|^1|^2|^1|^1|<10|<50|^7|^16;"
      .StartTable
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
         Call .TableCell(Wingdings2, tcFontName, 1, 3)
      .EndTable
      Call DrawDotLine(mvsp, strFormat, 7, 7)
      Call DrawDotLine(mvsp, strFormat, 9, 9)

      If mF2096Data.PayType = "BO" Then
           strPrint = "|(|" & IIf(mF2096Data.PayType = "BO", CHK, "") & "|)||โอนเงิน|" & mF2096Data.bankNameTh & "|เลขที่|" & Format_BookBankNo(mF2096Data.bookBankNo) & ";"
      Else
           strPrint = "|(|" & IIf(mF2096Data.PayType = "BO", CHK, "") & "|)||โอนเงิน||เลขที่|;"
      End If

      strFormat = "7>|^1|^2|^1|^1|<10|<50|^7|^16;"
      .StartTable
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
         Call .TableCell(Wingdings2, tcFontName, 1, 3)
      .EndTable
      Call DrawDotLine(mvsp, strFormat, 7, 7)
      Call DrawDotLine(mvsp, strFormat, 9, 9)
      
      i = 0
      j = 0
      dTxt1RowH = 0
      dTxtH = 0
      Call CalSignPart(mvsp, dTxtH)
      
      strFormat = "0|100;"
      strPrint = "|;"
      Call CalTable(mvsp, pcol, strFormat, strPrint, dTxt1RowH)
      i = dTxt1RowH
      While (.currentY + i + dTxtH <= .PageHeight - .MarginBottom - BOTTOM_ADJUST)
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
         i = 0
         j = j + 1
         If j = MIN_ROW_BEF_SIGN Then
            dTxtH = dTxtH + dTxt1RowH
         End If
         Call CalTable(mvsp, pcol, strFormat, strPrint, i)
      Wend
      
      strPrint = "|ลงชื่อ||ผู้รับเงิน||;"
      strFormat = "3>|>7|^36|<11|^38|<5;"
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "0|0|0.98|0|0.98|0")
      Call DrawDotLine(mvsp, strFormat, 3, 3)
      Call DrawDotLine(mvsp, strFormat, 5, 5)
      
      strFormat = "3>|>7|^36|<11|^38|<5;"
      strPrint = "||( " & mF2096Data.payeeName & " )|||;"
      tmpY1 = .currentY
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "0|0|0.98|0|0.98|0")
      tmpY2 = .currentY
      strPrint = "||||( " & mF2096Data.headName & " )|;"
      .currentY = tmpY1
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "0|0|0.98|0|0.98|0")
      tmpY1 = .currentY
      
      strFormat = "^2|^50|^2|^46;"
      strPrint = "|ตำแหน่ง  " & mF2096Data.payeePos & "||;"
      .currentY = tmpY2
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "0|0.98|0|0.98")
      tmpY2 = .currentY
      strPrint = "|||ตำแหน่ง  " & mF2096Data.headPos & ";"
      .currentY = tmpY1
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "0|0.98|0|0.98")
      
      strFormat = "^57|^38|^5;"
      strPrint = "|หัวหน้างาน|;"
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      
      If tmpY2 > .currentY Then
         .currentY = tmpY2
      End If
      
      strFormat = "0|100;"
      strPrint = "|;"
      i = 0
      Call CalTable(mvsp, pcol, strFormat, strPrint, i)
      While (.currentY + i <= .PageHeight - .MarginBottom - BOTTOM_ADJUST)
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
         i = 0
         Call CalTable(mvsp, pcol, strFormat, strPrint, i)
      Wend
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Sub

Private Sub CalSignPart(ByRef pVSP As SVSP, ByRef ptxtHeight As Double)
On Error GoTo ErrHandle
   Dim strFormat As String
   Dim strPrint As String
   Dim tmpY1 As Double
   Dim tmpY2 As Double
   Dim pcol() As Long

   ptxtHeight = 0
   tmpY1 = 0
   tmpY2 = 0
   With pVSP
      strPrint = "|ลงชื่อ||ผู้รับเงิน||;"
      strFormat = "3>|>7|^36|<11|^38|<5;"
      Call CalTable(pVSP, pcol, strFormat, strPrint, ptxtHeight)
      
      strFormat = "3>|>7|^36|<11|^38|<5;"
      strPrint = "||( " & mF2096Data.payeeName & " )|||;"
      Call CalTable(pVSP, pcol, strFormat, strPrint, tmpY1)
      strPrint = "||||( " & mF2096Data.headName & " )|;"
      Call CalTable(pVSP, pcol, strFormat, strPrint, tmpY2)
      
      strFormat = "^2|^50|^2|^46;"
      strPrint = "|ตำแหน่ง  " & mF2096Data.payeePos & "||;"
      Call CalTable(pVSP, pcol, strFormat, strPrint, tmpY1)
      strPrint = "|||ตำแหน่ง  " & mF2096Data.headPos & ";"
      Call CalTable(pVSP, pcol, strFormat, strPrint, tmpY2)
      
      strFormat = "^57|^38|^5;"
      strPrint = "|หัวหน้างาน|;"
      Call CalTable(pVSP, pcol, strFormat, strPrint, tmpY2)
      
      If tmpY2 > tmpY1 Then
         ptxtHeight = ptxtHeight + tmpY2
      Else
         ptxtHeight = ptxtHeight + tmpY1
      End If
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalSignPart")
   err.Raise gErrhandler.LastErrNo, "CalSignPart", gErrhandler.LastErrMsg
End Sub
