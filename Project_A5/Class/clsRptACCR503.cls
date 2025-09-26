VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR503"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Implements clsReport

Private Const MODULE_NAME = "clsRptACCR203"
Private Const SCREEN_ID = "ACCR203"

Private Const TITLE_NAME = "รายงานแบบ EF5 (งบเปรียบเทียบยอดธนาคาร / เงินฝากคลัง)"
Private Const C_ORIENTATION = orPortrait

Private HEAD_FORMAT As String
Private DETAIL_FORMAT  As String


Private mArray As CgrdArray
Private mArray_Rv As CgrdArray
Private mArray_Ex As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Dim strprint As String
Dim pcol() As Long
Dim OldEQTypeCode As String
Dim OldRentCode As String

Private Enum COL
   C_ORG_NAME
   C_BOOK_BANK_NAME
   C_BB_REMAIN_DATE
   C_BB_REMAIN_AMT_BR
   C_EX_TRANS_AMT
   C_TOTAL_EX
   C_RV_TRANS_AMT
   C_TOTAL_AMT
   C_DIF_GFMIS_AMT
   C_TOTAL_GFMIS
   C_BB_REMAIN_AMT
   C_COUNT
End Enum

Private Enum COL_RV
   C_DATA_DESC
   C_MONEY_AMT
   C_TOTAL_AMT
   C_COUNT
End Enum

Private Enum COL_EX
   C_DATA_DESC
   C_MONEY_AMT
   C_TOTAL_AMT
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
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mvsp = RHS
BEFORE_EXIT:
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
   Set mArray_Rv = New CgrdArray
   Set mArray_Ex = New CgrdArray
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

      'Call PrintFooterGlobal(mvsp, SCREEN_ID)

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
   Dim strData As String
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
      
      HEAD_FORMAT = ">25|^50|<!13|^!12;"
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!88|^!12|;", 2, 2)
      .StartTable
         Call .AddTable(HEAD_FORMAT, "", "|" & EF_HEADER & "||แบบ EF5", pcol())
         Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 4)
      .EndTable
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!88|^!12|;", 2, 2)

      HEAD_FORMAT = ">25|^50|>25;"
      strDate = "วันที่พิมพ์ : " & GetServerUserDate(True)
      If mParam("BOOK_BANK_TYPE") = BOOK_BANK_TYPE_E Or mParam("BOOK_BANK_TYPE") = BOOK_BANK_TYPE_T Then
         'Call .AddTable(HEAD_FORMAT, "", "|งบเปรียบเทียบยอดเงินฝากคลัง|", pcol())
         strData = "|งบเปรียบเทียบยอดเงินฝากคลัง|"
      Else
         'Call .AddTable(HEAD_FORMAT, "", "|งบเปรียบเทียบยอดเงินฝากธนาคาร|", pcol())
         strData = "|งบเปรียบเทียบยอดเงินฝากธนาคาร|"
      End If
      
      .StartTable
        Call .AddTable_MAdj(HEAD_FORMAT, strData & strDate & ";", pcol(), "0|0|1.6|;")
        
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
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER + 2
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   
'   Call mvsp.AddTable(HEAD_FORMAT, "", strprint, pcol())
   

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
Dim Rowcount As Long
Dim pData() As String
Dim i As Long
Dim strprint As String
Dim pcol() As Long
Dim cls As clsPipeData
Dim dbl_Amt As Double

   GetData = False
   
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_MONTH", mParam("TB_MM_MONTH")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_YYYY", mParam("TB_MM_YYYY")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mParam("BOOK_BANK_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_TYPE", mParam("BOOK_BANK_TYPE")) Then GoTo BEFORE_EXIT


   If Not CallService(gSaSc, "A5_LstCompareBBRemainD", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   ReDim pData(0 To COL.C_COUNT) As String
   Call mArray.Init(COL.C_COUNT)

   pData(COL.C_ORG_NAME) = gSaSc.SASDGetValue(rcode, "ORG_NAME")
   pData(COL.C_BOOK_BANK_NAME) = mParam("BOOK_BANK_NAME")
   pData(COL.C_BB_REMAIN_DATE) = ThaiShortDate2(gSaSc.SASDGetValue(rcode, "BB_REMAIN_DATE"))
   pData(COL.C_BB_REMAIN_AMT_BR) = Format_Money(gSaSc.SASDGetValue(rcode, "BB_REMAIN_AMT_BE"))
   pData(COL.C_EX_TRANS_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "EX_TRANS_AMT"))
   pData(COL.C_TOTAL_EX) = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_RV"))
   pData(COL.C_RV_TRANS_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "RV_TRANS_AMT"))
   pData(COL.C_TOTAL_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_AMT"))
   pData(COL.C_DIF_GFMIS_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "DIF_GFMIS_AMT"))
   pData(COL.C_TOTAL_GFMIS) = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_GFMIS"))
   pData(COL.C_BB_REMAIN_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "BB_REMAIN_AMT"))

   mArray.Add pData
   
   Rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   mArray_Ex.Init (COL_EX.C_COUNT)
   ReDim pData(0 To COL_EX.C_COUNT) As String
   dbl_Amt = 0
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, RowPipe, Rowcount, COL_EX.C_COUNT, rcode)
   For i = 0 To Rowcount - 1
      Call cls.SetValue(i, "RECORD")
      pData(COL_EX.C_DATA_DESC) = cls.GetValue(i)
      pData(COL_EX.C_MONEY_AMT) = cls.GetValue(i)
      
      dbl_Amt = dbl_Amt + pData(COL_EX.C_MONEY_AMT)
      pData(COL_EX.C_MONEY_AMT) = Format_Money(pData(COL_EX.C_MONEY_AMT))
      pData(COL_EX.C_TOTAL_AMT) = Format_Money(str(dbl_Amt))
      mArray_Ex.Add pData
   Next i
   
   Rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT_2"))
   mArray_Rv.Init (COL_RV.C_COUNT)
   ReDim pData(0 To COL_RV.C_COUNT) As String
   dbl_Amt = 0
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, RowPipe, Rowcount, COL_RV.C_COUNT, rcode)
   For i = 0 To Rowcount - 1
      Call cls.SetValue(i, "RECORD_2")
      pData(COL_RV.C_DATA_DESC) = cls.GetValue(i)
      pData(COL_RV.C_MONEY_AMT) = cls.GetValue(i)
      
      dbl_Amt = dbl_Amt + pData(COL_RV.C_MONEY_AMT)
      pData(COL_RV.C_MONEY_AMT) = Format_Money(pData(COL_RV.C_MONEY_AMT))
      pData(COL_RV.C_TOTAL_AMT) = Format_Money(str(dbl_Amt))
      mArray_Rv.Add pData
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
   Dim dbl_BalanceEx As Double
   Dim dbl_BalanceRv As Double
   Dim strRetData() As String
   Dim dblTmpLine As Double

   Operate = False
      With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      Call GetData(errcode)
      
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL + 2
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbNone
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If
      
      DETAIL_FORMAT = "<9|<31|<12|<48;"
'      strprint = "หน่วยงาน|" & mArray(1, COL.C_ORG_NAME) & "|บัญชีธนาคาร|" & mArray(1, COL.C_BOOK_BANK_NAME)
'      Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "0|0|0|0.95")
'      Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 2)
'      Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 4)

      dblTmpLine = .currentY
      strprint = mArray(1, COL.C_ORG_NAME)
      Call CalText_MAdj(mvsp, DETAIL_FORMAT, strprint, 2, "0|0.95|0|0", strRetData)
      
      For i = 0 To UBound(strRetData)
         If i = 0 Then
            strprint = "หน่วยงาน|"
         Else
            strprint = "|"
         End If
         strprint = strprint & strRetData(i) & "||;"
         Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "0|0.95|0|")
         Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 2)
      Next i
      
      .currentY = dblTmpLine
      
      strprint = mArray(1, COL.C_BOOK_BANK_NAME)
      Call CalText_MAdj(mvsp, DETAIL_FORMAT, strprint, 4, "0|0|0|0.95", strRetData)
      
      For i = 0 To UBound(strRetData)
         If i = 0 Then
            strprint = "||บัญชีธนาคาร|"
         Else
            strprint = "|||"
         End If
         strprint = strprint & strRetData(i)
         Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "0|0|0|0.95")
         Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 4)
      Next i

      
      
      DETAIL_FORMAT = "<40|<17|<43;"
      strprint = "|สำหรับงวดสิ้นสุดวันที่|" & mArray(1, COL.C_BB_REMAIN_DATE)
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 3)
      
      DETAIL_FORMAT = "<77|>18|<5;"
      strprint = "รายละเอียดบัญชีเงินฝากธนาคาร||"
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      
      strprint = "ยอดยกมา (ตามบัญชีแยกประเภท)|" & mArray(1, COL.C_BB_REMAIN_AMT_BR) & "|บาท"
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      
      DETAIL_FORMAT = "<5|<72|>18|<5;"
      strprint = "บวก|รับระหว่างงวด|" & mArray(1, COL.C_RV_TRANS_AMT) & "|บาท"
      
      .StartTable
         Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
         Call .TableCell(True, tcFontBold, 1, 1)
      .EndTable
      
      Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 3)
      
      strprint = "|รวม|" & mArray(1, COL.C_TOTAL_EX) & "|บาท"
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      
      strprint = "หัก|จ่ายระหว่างงวด|" & mArray(1, COL.C_EX_TRANS_AMT) & "|บาท"
      
      .StartTable
         Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
         Call .TableCell(True, tcFontBold, 1, 1)
      .EndTable
      
      
      If mParam("BOOK_BANK_TYPE") = BOOK_BANK_TYPE_E Or mParam("BOOK_BANK_TYPE") = BOOK_BANK_TYPE_T Then
         strprint = "|ผลต่างของเงินฝากในระบบ GFMIS กับบัญชีแยกประเภท|" & mArray(1, COL.C_DIF_GFMIS_AMT) & "|บาท"
         Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      End If
      
      Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 3)
      
      If mParam("BOOK_BANK_TYPE") = BOOK_BANK_TYPE_E Or mParam("BOOK_BANK_TYPE") = BOOK_BANK_TYPE_T Then
         strprint = "|ยอดคงเหลือ|" & mArray(1, COL.C_TOTAL_GFMIS) & "|บาท"
      Else
         strprint = "|ยอดคงเหลือ|" & mArray(1, COL.C_TOTAL_AMT) & "|บาท"
      End If
      
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      Call DrawUnderline(mvsp, "D", DETAIL_FORMAT, 3)
      
      DETAIL_FORMAT = "<100|;"
      strprint = "(ยอดคงเหลือนี้ต้องตรงกับยอดคงเหลือในบัญชีแยกประเภท)|"
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      
      Call .FreeLine
      
      strprint = "รายละเอียดตามสถานะเงินฝากธนาคาร|"
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      
      DETAIL_FORMAT = "<77|>18|<5;"
      strprint = "ยอดคงเหลือ ณ วันสิ้นงวด (ตาม Bank Statement)|" & mArray(1, COL.C_BB_REMAIN_AMT) & "|บาท"
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      
      If mArray_Ex.ItemCount > 0 Then
         DETAIL_FORMAT = "<5|<95;"
         strprint = "หัก|เช็คยังไม่ถึงกำหนดจ่ายเงิน (เช็คที่ยังไม่นำไปขึ้นเงิน)"
         
         .StartTable
            Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
            Call .TableCell(True, tcFontBold, 1, 1)
         .EndTable
      
         DETAIL_FORMAT = "<5|<42|>18|<5|<4|>18|<5;"
         
         For i = 1 To mArray_Ex.ItemCount
            If i = 1 Then
               strprint = "|" & mArray_Ex(i, COL_EX.C_DATA_DESC) & "|" & mArray_Ex(i, COL_EX.C_MONEY_AMT) & "|บาท||"
            Else
               strprint = "|" & mArray_Ex(i, COL_EX.C_DATA_DESC) & "|" & mArray_Ex(i, COL_EX.C_MONEY_AMT) & "|บาท||"
            End If
            
            If i = mArray_Ex.ItemCount Then
               strprint = strprint & mArray_Ex(i, COL_EX.C_TOTAL_AMT) & "|บาท"
            Else
               strprint = strprint & "|"
            End If
            
            Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
         Next i
         
         Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 3)
         Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 6)
         
         dbl_BalanceEx = val(Unformat_Money(mArray(1, COL.C_BB_REMAIN_AMT))) - val(Unformat_Money(mArray_Ex(mArray_Ex.ItemCount, COL_EX.C_TOTAL_AMT)))
         
         DETAIL_FORMAT = "<12|<38|>18|<5|<4|>18|<5;"
         strprint = "|ยอดคงเหลือ||||" & Format_Money(str(dbl_BalanceEx)) & "|บาท"
         Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
         
         If mArray_Rv.ItemCount > 0 Then
            Call .FreeLine
         End If
      Else
         dbl_BalanceEx = val(Unformat_Money(mArray(1, COL.C_BB_REMAIN_AMT)))
      End If
      
      If mArray_Rv.ItemCount > 0 Then
         DETAIL_FORMAT = "<5|<95;"
         strprint = "บวก|เช็คเงินฝากระหว่างทาง"
         
         .StartTable
            Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
            Call .TableCell(True, tcFontBold, 1, 1)
         .EndTable
         
         DETAIL_FORMAT = "<5|<42|>18|<5|<4|>18|<5;"
         
         For i = 1 To mArray_Rv.ItemCount
            If i = 1 Then
               strprint = "|" & mArray_Rv(i, COL_RV.C_DATA_DESC) & "|" & mArray_Rv(i, COL_RV.C_MONEY_AMT) & "|บาท||"
            Else
               strprint = "|" & mArray_Rv(i, COL_RV.C_DATA_DESC) & "|" & mArray_Rv(i, COL_RV.C_MONEY_AMT) & "|บาท||"
            End If
            
            If i = mArray_Rv.ItemCount Then
               strprint = strprint & mArray_Rv(i, COL_RV.C_TOTAL_AMT) & "|บาท"
            Else
               strprint = strprint & "|"
            End If
            
            Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
         Next i
         
         Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 3)
         Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 6)
         
         dbl_BalanceRv = dbl_BalanceEx + val(Unformat_Money(mArray_Rv(mArray_Rv.ItemCount, COL_RV.C_TOTAL_AMT)))
         
         DETAIL_FORMAT = "<12|<38|>18|<5|<4|>18|<5;"
         strprint = "|ยอดคงเหลือ||||" & Format_Money(str(dbl_BalanceRv)) & "|บาท"
         Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      End If
      
      DETAIL_FORMAT = "<5|<7|<38|>18|<5|<4|>18|<5;"
      Call DrawUnderline(mvsp, "D", DETAIL_FORMAT, 7)
            
      .EndDoc
      
      
      End With
         
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

