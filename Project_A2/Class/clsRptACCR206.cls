VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR206"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME As String = "รายงานรายละเอียดลูกหนี้ค่าเช่า"
Private Const C_ORIENTATION = orPortrait

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT  As String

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
Private bPrintDetail As Boolean
Private curRow As Integer

Private isLastPage As Boolean

Private Enum COL
   C_RENTER_ID
   C_RENTER_CODE
   C_RENTER_NAME
   C_RENTER_TITLE_NAME
   C_RENTER_FIRST_NAME
   C_RENTER_LAST_NAME
   C_RECEIVE_ADDR1
   C_STATUS
   C_DR_FNC_AMT
   C_CREDIT_AMT
   C_DEBIT_AMT
   C_RECOUP_AMT
   C_TOTAL_AMT
   C_REMAIN_AMT
   C_BALANCE_AMT
   C_REC_DETAIL
   C_WD_AMT
   C_COUNT
End Enum

Private Enum COL_DETAIL
   C_TYPE_ORDER
   C_DOC_DATE
   C_DOC_NO
   C_DETAIL
   C_DEBIT_AMT
   C_CREDIT_AMT
   C_WD_AMT
   C_REMAIN_AMT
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
   Dim tmpY As Double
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

'      HEAD_FORMAT = "<40|^20|>40;"
      
'      .FreeLine
      
'      tmpY = .currentY
'
'      .StartTable
'        strPrint = "||วันที่พิมพ์: " & GetServerUserDate(True)
'        Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
'        Call .TableCell(False, tcFontBold, 1, 3)
'        Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
'      .EndTable
'
'      HEAD_FORMAT = "<25|^50|>25;"
'      .currentY = tmpY
'      strPrint = "|" & TITLE_NAME & "|"
'      Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
      
'      HEAD_FORMAT = "<15|^70|>15;"
'      If mParam("RENT_YY_MM_NAME_FR") <> "" Then
'         strPrint = "|ค่าเช่าประจำเดือน " & mParam("RENT_YY_MM_NAME_FR")
'         If mParam("RENT_YY_MM_NAME_FR") <> mParam("RENT_YY_MM_NAME_TO") And mParam( _
'                 "RENT_YY_MM_NAME_TO") <> "" Then
'            strPrint = strPrint & " - " & mParam("RENT_YY_MM_NAME_TO")
'         End If
'      Else
'         strPrint = "|ประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
'      End If
'
'      strPrint = strPrint & "|"
'      Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())

      HEAD_FORMAT = "<25|^50|>25;"
      
      .StartTable
         Call .AddTable(HEAD_FORMAT, "", "|" & TITLE_NAME & "|", pcol())
                 
         If mParam("RENT_YY_MM_NAME_FR") <> "" Then
            strPrint = "|ค่าเช่าประจำเดือน "
            strPrint = strPrint & mParam("RENT_YY_MM_NAME_FR")
            If (mParam("RENT_YY_MM_NAME_TO") <> "") And (mParam("RENT_YY_MM_NAME_TO") <> mParam("RENT_YY_MM_NAME_FR")) Then
                   strPrint = strPrint & " -" & mParam("RENT_YY_MM_NAME_TO")
            End If
         Else
            strPrint = "|ประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
         End If
         
         strPrint = strPrint & "|วันที่พิมพ์: " & GetServerUserDate(True)
      
         Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
         Call .TableCell(False, tcFontBold, 2, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 2, 3)
      .EndTable
      
      Call .FreeLine
      
      .CancelPrintFile = False
      
      '=============== HEADER =============================
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbNone

      COLUMN_FORMAT2 = "<10|^30|^10|<50;"
      strPrint = "รหัสลูกหนี้|" & mArray(curRow, COL.C_RENTER_CODE) & "|ชื่อลูกหนี้|" & mArray( _
              curRow, COL.C_RENTER_NAME)
      Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
      Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
      Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 4)
        
      COLUMN_FORMAT2 = "<10|<90;"
      strPrint = "ที่อยู่ลูกหนี้|" & mArray(curRow, COL.C_RECEIVE_ADDR1)
      Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
      Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
        
      COLUMN_FORMAT2 = "<15|^30|^5|<17|>25|^8;"
      strPrint = "สถานะลูกหนี้|" & mArray(curRow, COL.C_STATUS) & "||วงเงินงบประมาณ|" & mArray( _
              curRow, COL.C_DR_FNC_AMT) & "|"
      Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
      Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
      Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 5)
        
      COLUMN_FORMAT2 = "<17|>28|^5|<17|>25|^8;"
      strPrint = "แจ้งหนี้ทั้งสิ้น|" & mArray(curRow, COL.C_DEBIT_AMT) & "||รับชำระทั้งสิ้น|" & _
              mArray(curRow, COL.C_CREDIT_AMT) & "|"
      Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
      Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
      Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 5)
        
      strPrint = "หักกลบลบหนี้ทั้งสิ้น|" & mArray(curRow, COL.C_RECOUP_AMT) & _
              "||ค้างชำระทั้งสิ้น|" & mArray(curRow, COL.C_REMAIN_AMT) & "|"
      Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
      Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
      Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 5)
      
      COLUMN_FORMAT2 = "<18|>27|^5|<17|>25|^8;"
      strPrint = "วงเงินงบประมาณคงเหลือ|" & mArray(curRow, COL.C_TOTAL_AMT) & _
              "||รอถอนคืนทั้งสิ้น|" & mArray(curRow, COL.C_WD_AMT) & "|"
      Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
      Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
      Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 5)
      .FreeLine
        
      .TableBorder = tbAll
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = True
      strPrint = "วันที่|เลขที่เอกสาร|รายละเอียด|แจ้งหนี้|ชำระ|หักกลบลบหนี้"
      Call .AddTable_MAdj("^12|^16|^33|^13|^13|^13;", strPrint, pcol, "")
      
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

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
   
         .TableBorder = tbNone
         bPrintDetail = False
         COLUMN_FORMAT2 = "<10|^30|^10|<50;"
         strPrint = "รหัสลูกหนี้||ชื่อลูกหนี้|"
         Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
         Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
         Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 4)
         
         COLUMN_FORMAT2 = "<10|<90;"
         strPrint = "ที่อยู่ลูกหนี้|"
         Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
         Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
         
         COLUMN_FORMAT2 = "<15|^30|^5|<17|>25|^8;"
         strPrint = "สถานะลูกหนี้|||วงเงินเดบิต||"
         Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
         Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
         Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 5)
         
         COLUMN_FORMAT2 = "<17|>28|^5|<17|>25|^8;"
         strPrint = "ยอดเงินเดบิตทั้งสิ้น|||ยอดเงินเครดิตทั้งสิ้น||"
         Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
         Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
         Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 5)
         
         strPrint = "ยอดค้างชำระทั้งสิ้น|||ยอดรอถอนคืนทั้งสิ้น||"
         Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
         Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
         Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 5)
         strPrint = "วงเงินเดบิตคงเหลือทั้งสิ้น|||||"
         Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
         Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
         
         .FreeLine
         .TableBorder = tbAll
         
         .FontBold = True
         
         strPrint = "วันที่|เลขที่เอกสาร|รายละเอียด|เดบิต|เครดิต|ค้างชำระ|ชำระเกิน/ลดหนี้"
         Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol, "")
   
   End With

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
Dim pData2(0 To COL_DETAIL.C_COUNT) As String
Dim i As Long
Dim strPrint As String
Dim pcol() As Long
Dim cls As clsPipeData

   GetData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", mParam("RENTER_TYPE")) Then GoTo BEFORE_EXIT
   'ศูนย์ผู้ให้เช่า
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_FR", mParam("RENT_ORG_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_TO", mParam("RENT_ORG_CODE_TO")) Then GoTo BEFORE_EXIT
   'ประเภทงาน
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK", mParam("ORG_TASK")) Then GoTo BEFORE_EXIT
   'ค่าเช่าประจำเดือน
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YYYY_MM_FR", mParam("RENT_YYYY_MM_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YYYY_MM_TO", mParam("RENT_YYYY_MM_TO")) Then GoTo BEFORE_EXIT
   
   If mParam("RENTER_CODE_FR") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_FR", mParam("RENTER_CODE_FR")) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_TO", mParam("RENTER_CODE_TO")) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "A2_RepACCR206", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = Val(gSaSc.SASDGetValue(rcode, "REC_COUNT"))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, RowPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call mArray.Init(COL.C_COUNT)
   Call mArray_Detail.Init(COL_DETAIL.C_COUNT)
   For i = 0 To RowCount - 1
      Call cls.SetValue(i, "RECORD")

      pData(COL.C_RENTER_ID) = cls.GetValue(i)
      pData(COL.C_RENTER_CODE) = cls.GetValue(i)
      pData(COL.C_RENTER_TITLE_NAME) = cls.GetValue(i)
      pData(COL.C_RENTER_FIRST_NAME) = cls.GetValue(i)
      pData(COL.C_RENTER_LAST_NAME) = cls.GetValue(i)
      pData(COL.C_RECEIVE_ADDR1) = cls.GetValue(i)
      pData(COL.C_STATUS) = cls.GetValue(i)
      pData(COL.C_DR_FNC_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_CREDIT_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_DEBIT_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_RECOUP_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_REMAIN_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_TOTAL_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_WD_AMT) = Format_Money(cls.GetValue(i))
      
      pData(COL.C_REC_DETAIL) = gSaSc.SASDGetValue(rcode, "REC_COUNT_2[" & i & "]")
      pData(COL.C_BALANCE_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "BALANCE_AMT[" & i & "]"))
      
      If pData(COL.C_STATUS) = ACTIVE_CODE Then
         pData(COL.C_STATUS) = ACTIVE_NAME
      Else
         pData(COL.C_STATUS) = CANCEL_NAME
      End If
      
      pData(COL.C_RENTER_NAME) = Format_RenterName(pData(COL.C_RENTER_TITLE_NAME), pData(COL.C_RENTER_FIRST_NAME), pData(COL.C_RENTER_LAST_NAME))
      
      mArray.Add pData
   Next i

   RowCount = Val(gSaSc.SASDGetValue(rcode, "REC_COUNT_DETAIL"))
   If Not cls.Init(gSaSc, RowPipe, RowCount, COL_DETAIL.C_COUNT, rcode) Then GoTo BEFORE_EXIT

   For i = 0 To RowCount - 1
      Call cls.SetValue(i, "RECORD_2")

      pData2(COL_DETAIL.C_TYPE_ORDER) = cls.GetValue(i)
      pData2(COL_DETAIL.C_DOC_DATE) = ThaiDate(cls.GetValue(i))
      pData2(COL_DETAIL.C_DOC_NO) = cls.GetValue(i)
      pData2(COL_DETAIL.C_DETAIL) = cls.GetValue(i)
      pData2(COL_DETAIL.C_DEBIT_AMT) = Format_Money(cls.GetValue(i))
      pData2(COL_DETAIL.C_CREDIT_AMT) = Format_Money(cls.GetValue(i))
      pData2(COL_DETAIL.C_WD_AMT) = Format_Money(Abs(cls.GetValue(i)))
      pData2(COL_DETAIL.C_REMAIN_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_AMT[" & i & "]"))
      
      If Unformat_Money(pData2(COL_DETAIL.C_CREDIT_AMT)) <> 0 Then
         pData2(COL_DETAIL.C_CREDIT_AMT) = Format_Money(Abs(pData2(COL_DETAIL.C_CREDIT_AMT)))
      End If
            
      mArray_Detail.Add pData2
   Next i

   curRow = 1
   GetData = True

BEFORE_EXIT:
   Set cls = Nothing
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
Dim j As Long
Dim dblTextHieght As Double
Dim lngDetailCount As Long
Dim dblSumWdAmt As Double
Dim totalInvAmt As Double
Dim totalRcpAmt As Double
Dim totalRecoupAmt As Double

totalInvAmt = 0
totalRcpAmt = 0
totalRecoupAmt = 0

Dim strDetail As String

   Operate = False
      With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = "^12|<16|<33|>13|>13|>13;"
      COLUMN_FORMAT = "^12|^16|^33|^13|^13|^13;"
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
      
      If Not mArray.ItemCount > 0 Then
         Call PrintHeader
         .EndDoc
         GoTo BEFORE_EXIT
      End If

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbNone
      bPrintDetail = False
      lngDetailCount = 1
      dblSumWdAmt = 0
      
         For i = 1 To mArray.ItemCount
'              If i <> 1 Then .NewPage
'            .TableBorder = tbNone
            bPrintDetail = False
'            COLUMN_FORMAT2 = "<10|^30|^10|<50;"
'            strDetail = "รหัสลูกหนี้|" & mArray(i, COL.C_RENTER_CODE) & "|ชื่อลูกหนี้|" & mArray(i, COL.C_RENTER_NAME)
'            Call .AddTable_MAdj(COLUMN_FORMAT2, strDetail, pcol, "")
'            Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
'            Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 4)
'
'            COLUMN_FORMAT2 = "<10|<90;"
'            strDetail = "ที่อยู่ลูกหนี้|" & mArray(i, COL.C_RECEIVE_ADDR1)
'            Call .AddTable_MAdj(COLUMN_FORMAT2, strDetail, pcol, "")
'            Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
'
'            COLUMN_FORMAT2 = "<15|^30|^5|<17|>25|^8;"
'            strDetail = "สถานะลูกหนี้|" & mArray(i, COL.C_STATUS) & "||วงเงินงบประมาณ|" & mArray(i, COL.C_DR_FNC_AMT) & "|"
'            Call .AddTable_MAdj(COLUMN_FORMAT2, strDetail, pcol, "")
'            Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
'            Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 5)
'
'            COLUMN_FORMAT2 = "<17|>28|^5|<17|>25|^8;"
'            strDetail = "แจ้งหนี้ทั้งสิ้น|" & mArray(i, COL.C_DEBIT_AMT) & "||รับชำระทั้งสิ้น|" & mArray(i, COL.C_CREDIT_AMT) & "|"
'            Call .AddTable_MAdj(COLUMN_FORMAT2, strDetail, pcol, "")
'            Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
'            Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 5)
'
'            strDetail = "หักกลบลบหนี้ทั้งสิ้น|" & mArray(i, COL.C_RECOUP_AMT) & "||ค้างชำระทั้งสิ้น|" & mArray(i, COL.C_REMAIN_AMT) & "|"
'            Call .AddTable_MAdj(COLUMN_FORMAT2, strDetail, pcol, "")
'            Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
'            Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 5)
'
'            COLUMN_FORMAT2 = "<18|>27|^5|<17|>25|^8;"
'            strDetail = "วงเงินงบประมาณคงเหลือ|" & mArray(i, COL.C_TOTAL_AMT) & "||รอถอนคืนทั้งสิ้น|" & mArray(i, COL.C_WD_AMT) & "|"
'            Call .AddTable_MAdj(COLUMN_FORMAT2, strDetail, pcol, "")
'            Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 2)
'            Call DrawUnderline(mvsp, "S", COLUMN_FORMAT2, 5)
'
'            .FreeLine
            .TableBorder = tbAll
'
'            .FontBold = True
'
'            strDetail = "วันที่|เลขที่เอกสาร|รายละเอียด|แจ้งหนี้|ชำระ|หักกลบลบหนี้"
'            Call .AddTable_MAdj(COLUMN_FORMAT, strDetail, pcol, "")
'
'            .FontBold = False
            
            For j = 1 To Val(mArray(i, COL.C_REC_DETAIL))
               bPrintDetail = True
               strDetail = mArray_Detail(lngDetailCount, COL_DETAIL.C_DOC_DATE) & "|" & mArray_Detail(lngDetailCount, COL_DETAIL.C_DOC_NO) & _
                                   "|" & mArray_Detail(lngDetailCount, COL_DETAIL.C_DETAIL) & "|" & mArray_Detail(lngDetailCount, COL_DETAIL.C_DEBIT_AMT) & _
                                   "|" & mArray_Detail(lngDetailCount, COL_DETAIL.C_CREDIT_AMT) & "|" & mArray_Detail(lngDetailCount, COL_DETAIL.C_WD_AMT)
                                   
               totalInvAmt = totalInvAmt + Val(Unformat_Money(mArray_Detail(lngDetailCount, COL_DETAIL.C_DEBIT_AMT)))
               totalRcpAmt = totalRcpAmt + Val(Unformat_Money(mArray_Detail(lngDetailCount, COL_DETAIL.C_CREDIT_AMT)))
               totalRecoupAmt = totalRecoupAmt + Val(Unformat_Money(mArray_Detail(lngDetailCount, COL_DETAIL.C_WD_AMT)))
               Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "||0.9|||")
               
               lngDetailCount = lngDetailCount + 1
            Next j
            
            .FontBold = True
            strDetail = "รวม |||" & Format_Money(str(totalInvAmt)) & "|" & Format_Money(str(totalRcpAmt)) & "|" & Format_Money(str(totalRecoupAmt))
            
            dblTextHieght = 0
            Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHieght)
            If (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
                .NewPage
            End If
                
            .StartTable
                Call DrawLineHorizonSpecial(mvsp, pcol(), ">61|^0|^0|>13|>13|>13;", 1, 6)
'                Call .AddExportCol(sExpCol)
                Call .AddTable_MAdj(">61|^0|^0|>13|>13|>13;", strDetail, pcol, "")
                Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 6)
                Call DrawLineHorizonSpecial(mvsp, pcol(), ">61|^0|^0|>13|>13|>13;", 1, 6)
            .EndTable
                
'            Call .AddTable_MAdj("^12|<16|<33|>13|>13|>13;", strDetail, pcol, "||0.9|||")
            .FontBold = G_FONTBOLDDETAIL
            totalInvAmt = 0
            totalRcpAmt = 0
            totalRecoupAmt = 0
            
            bPrintDetail = False
            If i <> mArray.ItemCount Then
               curRow = i + 1
               .NewPage
            End If
         Next i
         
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

