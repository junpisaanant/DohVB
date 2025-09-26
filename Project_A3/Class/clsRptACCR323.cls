VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR323"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Implements clsReport

Private Const MODULE_NAME = "clsRptACCR323"
Private Const SCREEN_ID = "ACCR323"

Private Const TITLE_NAME = "รายงานฐานะเงินทดรองจ่าย"
Private Const C_ORIENTATION = orPortrait

Private HEAD_FORMAT As String
Private DETAIL_FORMAT  As String


Private mCArray As CgrdArray
'Private mCArray_Rv As CgrdArray
'Private mCArray_Ex As CgrdArray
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

Dim isLastPage As Boolean

Private Enum COL
   ADVANCE_TOTAL_AMT
   DEBT_AMT
   VOUCHER_AMT
   BANK_AMT
   CASH_AMT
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

   Set mCArray = New CgrdArray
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

      'Call PrintFooterGlobal(mvsp, SCREEN_ID)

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
      
      If mParam("ORG_CODE") = "240-00" Then
            Call .AddTable("^100|;", "", "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|;", pcol())
      Else
            Call .AddTable("^100|;", "", mParam("ORG_NAME") & " กรมทางหลวง|;", pcol())
      End If

      Call .AddTable("^100|;", "", "รายการฐานะเงินทดรองจ่าย|;", pcol())
      Call .AddTable("^100|;", "", "ณ วันที่ " & ThaiLongDate(DateDMY2YMD(mParam("TRANS_DATE"))) & "|;", pcol())
      
      Call .FreeLine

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


Private Function GetData(errCode As Long) As Boolean
      On Error GoTo ErrHandle
      Dim pData() As String
      Dim pSASD As Long
      Dim rcode As Long
      Dim i As Long
      Dim cls As clsPipeData
      Dim rowCount As Long
      Dim tmpArray As CgrdArray
      GetData = False
         
      Set mCArray = New CgrdArray
'      Set mCollection = New Collection
      
      Set tmpArray = New CgrdArray
      Call mCArray.Init(COL.C_COUNT)
      Set cls = New clsPipeData
      pSASD = gSaSc.SASDAlloc
   
      If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
      'input Data
      
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "TRAN_DATE", DateDMY2YMD(mParam("TRANS_DATE"))) Then GoTo BEFORE_EXIT
      If Not CallService(gSaSc, "A3_RptACCR323", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      
      'Check data
      If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
      rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
      Set cls = New clsPipeData
      Call cls.Init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode)
      Call cls.SetValue(COL.ADVANCE_TOTAL_AMT, "ADVANCE_TOTAL_AMT")
      Call cls.SetValue(COL.DEBT_AMT, "DEBT_AMT")
      Call cls.SetValue(COL.VOUCHER_AMT, "VOUCHER_AMT")
      Call cls.SetValue(COL.BANK_AMT, "BANK_AMT")
      Call cls.SetValue(COL.CASH_AMT, "CASH_AMT")
         
      'Output
      For i = 0 To rowCount - 1
         ReDim pData(COL.C_COUNT) As String
         ReDim pData(0 To COL.C_COUNT) As String
         pData(COL.ADVANCE_TOTAL_AMT) = Format_Money(cls.GetValue(COL.ADVANCE_TOTAL_AMT))
         pData(COL.DEBT_AMT) = Format_Money(cls.GetValue(COL.DEBT_AMT))
         pData(COL.VOUCHER_AMT) = Format_Money(cls.GetValue(COL.VOUCHER_AMT))
         pData(COL.BANK_AMT) = Format_Money(cls.GetValue(COL.BANK_AMT))
         pData(COL.CASH_AMT) = Format_Money(cls.GetValue(COL.CASH_AMT))
         mCArray.Add pData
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
   
   Dim i As Long
   Dim dbl_BalanceEx As Double
   Dim dbl_BalanceRv As Double
   Dim strRetData() As String
   Dim dblTmpLine As Double
   Dim totRemain As Double
   Dim totalBalance As Double
   Dim totDebitAmt As Double
   Dim strOffName As String
   Dim strTotal As String
   

   Operate = False
      With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      Call GetData(errCode)
      
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL + 2
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbNone
      
      If Not mCArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If
      
      DETAIL_FORMAT = "<50|>23|<4|>23;"
      strprint = "วงเงินทดรองจ่ายรับจากคลัง|-||" & mCArray(1, COL.ADVANCE_TOTAL_AMT)
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      
      
      DETAIL_FORMAT = "<10|<40|>23|<4|>23;"
      strprint = "หัก|ลูกหนี้เงินทดรองจ่าย|" & mCArray(1, COL.DEBT_AMT) & "||-"
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      
      strprint = "|หน่วยงานย่อย|-||-"
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      
      
      totDebitAmt = val(Unformat_Money(mCArray(1, COL.DEBT_AMT))) + val(Unformat_Money(mCArray(1, COL.VOUCHER_AMT)))
      strTotal = Format_Money(str(totDebitAmt))
      strprint = "|ใบสำคัญเงินทดรองจ่าย|" & mCArray(1, COL.VOUCHER_AMT) & "||" & strTotal
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 5)
      
      totRemain = val(Unformat_Money(mCArray(1, COL.ADVANCE_TOTAL_AMT))) - val(Unformat_Money(mCArray(1, COL.DEBT_AMT))) - val(Unformat_Money(mCArray(1, COL.VOUCHER_AMT)))
      strTotal = Format_Money(str(totRemain))
      strprint = "คงเหลือ||-||" & strTotal
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      
      strprint = "|เงินฝากธนาคาร|" & mCArray(1, COL.BANK_AMT) & "||-"
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      
      totalBalance = val(Unformat_Money(mCArray(1, COL.BANK_AMT))) + val(Unformat_Money(mCArray(1, COL.CASH_AMT)))
      strTotal = Format_Money(str(totalBalance))
      strprint = "|เงินสดในมือ|" & mCArray(1, COL.CASH_AMT) & "||" & strTotal
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 3)
      Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 5)
      
      .FreeLine
      .FreeLine
      .FreeLine
            
      DETAIL_FORMAT = "<40|^55|^5;"
      strprint = "|ลงชื่อ ................................................................................ ผู้รับผิดชอบ|"
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      
      strOffName = "( " & mParam("OFFICER_NAME") & " )"
      strprint = "|" & strOffName & "|"
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
      
      strOffName = "ตำแหน่ง " & mParam("OFFICER_POS")
      strprint = "|" & strOffName & "|"
      Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
   
            
      .EndDoc
      
      
      End With
         
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function


