VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR201"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Implements clsReport

Private Const TITLE_NAME = "รายงานสรุปใบแจ้งหนี้ค่าเช่า"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT  As String
Private DETAIL_FORMAT_AMT As String

Private isLastPage As Boolean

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

Private Enum COL
   C_RENT_ORG_CODE
   C_RENT_ORG_NAME
   C_RENTER_CODE
   C_RENTER_NAME
   C_RENT_YEAR_MONTH
   C_DOC_NO
   C_DOC_DATE
   C_SK_DOC_NO
   C_SK_DOC_DATE
   C_REF_DOC_NO
   C_W_AMT
   C_C_AMT
   C_V_AMT
   C_O_AMT
   C_S_AMT
   C_VAT_AMT
   C_TOTAL_AMT
   C_RECEIVE_AMT
   C_DEBT_AMT
   C_OVER_AMT
   C_RB_WD_AMT
   C_ORDER_NO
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
   
   Dim DelimitterChar As String
   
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
      
      .StartTable
         Call .AddTable(HEAD_FORMAT, "", "|" & TITLE_NAME & "|", pcol())
         
         strBudget = mParam("BUDGET_YEAR")
         
         If mParam("MONTH_FROM") <> "" Then
            strPrint = "|ค่าเช่าประจำเดือน "
            strPrint = strPrint & mParam("MONTH_FROM") & " " & mParam("YEAR_FROM")
            If (mParam("MONTH_TO") <> "") And (mParam("MONTH_TO") <> mParam("MONTH_FROM")) Then
                   strPrint = strPrint & " -" & mParam("MONTH_TO") & " " & mParam("YEAR_TO")
            End If
         Else
            strPrint = "|ค่าเช่าประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
         End If
         
         strPrint = strPrint & "|วันที่พิมพ์: " & GetServerUserDate(True)
      
         Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
         Call .TableCell(False, tcFontBold, 2, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 2, 3)
      .EndTable

      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 5
      .FontBold = False
      strPrint = "เงื่อนไข: " 'ปีงบประมาณ " & mParam("BUDGET_YEAR")
      
      DelimitterChar = ""
      
      If mParam("JR_RCP_BG_YEAR") <> "" Then
         strPrint = strPrint & DelimitterChar & " ปีงบฯ ที่เงินเข้ากระทรวงการคลัง " & mParam("JR_RCP_BG_YEAR")
         DelimitterChar = ", "
      End If
      
      If mParam("RENTER_TYPE") <> "" Then
         strPrint = strPrint & DelimitterChar & " ประเภทผู้เช่า " & GetRenterTypeDesc(mParam("RENTER_TYPE"))
         DelimitterChar = ", "
      End If
      
      If mParam("RENTER_CODE_FROM") <> "" And mParam("RENTER_CODE_FROM") <> mParam("RENTER_CODE_TO") Then
         strPrint = strPrint & DelimitterChar & " รหัสผู้เช่า " & mParam("RENTER_CODE_FROM") & " ถึง " & mParam("RENTER_CODE_TO")
         DelimitterChar = ", "
      ElseIf mParam("RENTER_CODE_FROM") <> "" Then
         strPrint = strPrint & DelimitterChar & " รหัสผู้เช่า " & mParam("RENTER_CODE_FROM") & "  " & mParam("RENTER_NAME_FROM")
         DelimitterChar = ", "
      End If
      
       If mParam("RENT_ORG_FR") <> gConstOrgFormat And mParam("RENT_ORG_FR") <> mParam("RENT_ORG_TO") Then
         strPrint = strPrint & DelimitterChar & " ผู้ให้เช่า " & mParam("RENT_ORG_FR") & " ถึง " & mParam("RENT_ORG_TO")
         DelimitterChar = ", "
      ElseIf mParam("RENT_ORG_FR") <> gConstOrgFormat Then
         strPrint = strPrint & DelimitterChar & " ผู้ให้เช่า " & mParam("RENT_ORG_FR") & " " & mParam("RENT_ORG_NAME")
         DelimitterChar = ", "
      End If
      
      strPrint = strPrint & "|"
      
      
      Call .AddTable("100|;", "", strPrint, pcol())
      
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
      strPrint = ""
      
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

Dim dblCurY As Double
Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER - 2
   mvsp.FontBold = False
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 17)
   dblCurY = mvsp.currentY
   strPrint = "ลำดับ|ค่าเช่า|วันที่|เลขที่|เลขที่|ลงวันที่|เอกสารอ้างอิง|แจ้งหนี้|||||||รับเงินจาก|ค้างชำระ|ชำระเกิน"
   Call mvsp.AddExportCol("รหัสศูนย์|รหัสหน่วยงาน|")
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol(), "")
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 8, 8)
   strPrint = "ที่|ประจำเดือน|เอกสาร|เอกสาร|หนังสือ|หนังสือ|เลขที่|รหัส W|รหัส C|รหัส V|รหัส O|รหัส S|VAT|รวม|กรมบัญชีกลาง||/ ลดหนี้"
   Call mvsp.AddExportCol("เครื่องจักรกล|ผู้เช่า|")
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol(), "")
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 17)
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 1, dblCurY, mvsp.currentY)
   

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
Dim strMoney() As String

   GetData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JR_RCP_BG_YEAR", mParam("JR_RCP_BG_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YEAR_MONTH_FR", mParam("YEAR_MONTH_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YEAR_MONTH_TO", mParam("YEAR_MONTH_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", mParam("RENTER_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_FROM", mParam("RENTER_CODE_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_TO", mParam("RENTER_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_FR", Unformat_Org(mParam("RENT_ORG_FR"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_TO", Unformat_Org(mParam("RENT_ORG_TO"))) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_RepACCR201", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.C_RENT_ORG_CODE, "RENT_ORG_CODE")
   Call cls.SetValue(COL.C_RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(COL.C_RENTER_CODE, "RENTER_CODE")
   Call cls.SetValue(COL.C_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL.C_RENT_YEAR_MONTH, "RENT_YEAR_MONTH")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_SK_DOC_NO, "SK_DOC_NO")
   Call cls.SetValue(COL.C_SK_DOC_DATE, "SK_DOC_DATE")
   Call cls.SetValue(COL.C_REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.C_W_AMT, "W_AMT")
   Call cls.SetValue(COL.C_C_AMT, "C_AMT")
   Call cls.SetValue(COL.C_V_AMT, "V_AMT")
   Call cls.SetValue(COL.C_O_AMT, "O_AMT")
   Call cls.SetValue(COL.C_S_AMT, "S_AMT")
   Call cls.SetValue(COL.C_VAT_AMT, "VAT_AMT")
   Call cls.SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL.C_RECEIVE_AMT, "RECEIVE_AMT")
   Call cls.SetValue(COL.C_DEBT_AMT, "DEBT_AMT")
   Call cls.SetValue(COL.C_OVER_AMT, "OVER_AMT")
   Call cls.SetValue(COL.C_RB_WD_AMT, "RB_WD_AMT")
   Call cls.SetValue(COL.C_ORDER_NO, "ORDER_NO")
   
   Call mArray.Init(COL.C_COUNT)
   For i = 0 To RowCount - 1
      pData(COL.C_RENT_ORG_CODE) = cls.GetValue(COL.C_RENT_ORG_CODE)
      pData(COL.C_RENT_ORG_NAME) = cls.GetValue(COL.C_RENT_ORG_NAME)
      pData(COL.C_RENTER_CODE) = cls.GetValue(COL.C_RENTER_CODE)
      pData(COL.C_RENTER_NAME) = cls.GetValue(COL.C_RENTER_NAME)
      pData(COL.C_RENT_YEAR_MONTH) = cls.GetValue(COL.C_RENT_YEAR_MONTH)
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_SK_DOC_NO) = cls.GetValue(COL.C_SK_DOC_NO)
      pData(COL.C_SK_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_SK_DOC_DATE))
      pData(COL.C_REF_DOC_NO) = cls.GetValue(COL.C_REF_DOC_NO)
      pData(COL.C_W_AMT) = Format_Money(cls.GetValue(COL.C_W_AMT))
      pData(COL.C_C_AMT) = Format_Money(cls.GetValue(COL.C_C_AMT))
      pData(COL.C_V_AMT) = Format_Money(cls.GetValue(COL.C_V_AMT))
      pData(COL.C_O_AMT) = Format_Money(cls.GetValue(COL.C_O_AMT))
      pData(COL.C_S_AMT) = Format_Money(cls.GetValue(COL.C_S_AMT))
      pData(COL.C_VAT_AMT) = Format_Money(cls.GetValue(COL.C_VAT_AMT))
      pData(COL.C_TOTAL_AMT) = Format_Money(cls.GetValue(COL.C_TOTAL_AMT))
      pData(COL.C_RECEIVE_AMT) = Format_Money(cls.GetValue(COL.C_RECEIVE_AMT))
      pData(COL.C_DEBT_AMT) = Format_Money(cls.GetValue(COL.C_DEBT_AMT))
      pData(COL.C_OVER_AMT) = Format_Money(cls.GetValue(COL.C_OVER_AMT))
      pData(COL.C_RB_WD_AMT) = Format_Money(cls.GetValue(COL.C_RB_WD_AMT))
      pData(COL.C_ORDER_NO) = cls.GetValue(COL.C_ORDER_NO)
      
      If pData(COL.C_W_AMT) <> "-" Then
         strMoney = Split(pData(COL.C_W_AMT), ".")
         If strMoney(1) = "00" Then
            pData(COL.C_W_AMT) = strMoney(0)
         End If
      End If

      If pData(COL.C_C_AMT) <> "-" Then
         strMoney = Split(pData(COL.C_C_AMT), ".")
         If strMoney(1) = "00" Then
            pData(COL.C_C_AMT) = strMoney(0)
         End If
      End If

      If pData(COL.C_V_AMT) <> "-" Then
         strMoney = Split(pData(COL.C_V_AMT), ".")
         If strMoney(1) = "00" Then
            pData(COL.C_V_AMT) = strMoney(0)
         End If
      End If

      If pData(COL.C_O_AMT) <> "-" Then
         strMoney = Split(pData(COL.C_O_AMT), ".")
         If strMoney(1) = "00" Then
            pData(COL.C_O_AMT) = strMoney(0)
         End If
      End If

      If pData(COL.C_S_AMT) <> "-" Then
         strMoney = Split(pData(COL.C_S_AMT), ".")
         If strMoney(1) = "00" Then
            pData(COL.C_S_AMT) = strMoney(0)
         End If
      End If

      If pData(COL.C_VAT_AMT) <> "-" Then
         strMoney = Split(pData(COL.C_VAT_AMT), ".")
         If strMoney(1) = "00" Then
            pData(COL.C_VAT_AMT) = strMoney(0)
         End If
      End If

      If pData(COL.C_TOTAL_AMT) <> "-" Then
         strMoney = Split(pData(COL.C_TOTAL_AMT), ".")
         If strMoney(1) = "00" Then
            pData(COL.C_TOTAL_AMT) = strMoney(0)
         End If
      End If

      If pData(COL.C_RECEIVE_AMT) <> "-" Then
         strMoney = Split(pData(COL.C_RECEIVE_AMT), ".")
         If strMoney(1) = "00" Then
            pData(COL.C_RECEIVE_AMT) = strMoney(0)
         End If
      End If

      If pData(COL.C_DEBT_AMT) <> "-" Then
         strMoney = Split(pData(COL.C_DEBT_AMT), ".")
         If strMoney(1) = "00" Then
            pData(COL.C_DEBT_AMT) = strMoney(0)
         End If
      End If

      If pData(COL.C_OVER_AMT) <> "-" Then
         strMoney = Split(pData(COL.C_OVER_AMT), ".")
         If strMoney(1) = "00" Then
            pData(COL.C_OVER_AMT) = strMoney(0)
         End If
      End If

      If pData(COL.C_RB_WD_AMT) <> "-" Then
         strMoney = Split(pData(COL.C_RB_WD_AMT), ".")
         If strMoney(1) = "00" Then
            pData(COL.C_RB_WD_AMT) = strMoney(0)
         End If
      End If
      
'      pData(COL.C_RENTER_NAME) = Format_RenterName(pData(COL.C_RENTER_TITLE_NAME), pData(COL.C_RENTER_FIRST_NAME), pData(COL.C_RENTER_LAST_NAME))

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
   Dim int_NO As Integer
   Dim strDetail As String
   Dim dblTextHieght As Double

   Dim sOldRenter As String
   Dim sNewRenter As String
   Dim sOldOrg As String
   Dim sNewOrg As String

   Dim sExpCol As String

   Operate = False
   With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = "^4|^6|^7|<9|<8|^7|<8|>5|>5|>5|>5|>5|>5|>5|>6|>6|>5;"
      COLUMN_FORMAT = "^4|^6|^7|^9|^8|^7|^8|^35|^0|^0|^0|^0|^0|^0|^6|^6|^!5;"
      COLUMN_FORMAT2 = "^4|^6|^7|^9|^8|^7|^8|^5|^5|^5|^5|^5|^5|^5|^6|^6|^!5;"
      DETAIL_FORMAT_AMT = "^0|^0|^0|^0|^0|^0|>49|>5|>5|>5|>5|>5|>5|>5|>6|>6|>5;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT - 250
      .MarginRight = G_MARGINRIGHT - 250
      .Orientation = C_ORIENTATION
      '      If Not GetData(errcode) Then Exit Function
      Call GetData(errcode)
      '/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 2
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      For i = 1 To mArray.ItemCount
         sNewRenter = (mArray(i, COL.C_RENTER_CODE) & mArray(i, COL.C_RENTER_NAME))
         sNewOrg = mArray(i, COL.C_RENT_ORG_CODE)
         If i = 1 Then
            sOldRenter = ""
            sOldOrg = ""
         End If
               
         sExpCol = sNewOrg & "|" & mArray(i, COL.C_RENTER_CODE) & "|" 'Join$(Array(sNewOrg, mArray(i, COL.C_RENTER_CODE)), "|")
            
         If sNewOrg <> sOldOrg Then
            strDetail = "ศูนย์ฯ ผู้ให้เช่า: " & mArray(i, COL.C_RENT_ORG_CODE) & "  " & mArray(i, COL.C_RENT_ORG_NAME) & "|"
            dblTextHieght = 0
            Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHieght)
            If (.currentY + (dblTextHieght * 2)) > (.PageHeight - .MarginBottom) Then
               .NewPage
            End If
                  
            Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
            .StartTable
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj("<100|;", strDetail, pcol, "")
            Call .TableCell(True, tcFontBold, 1, 1)
            .EndTable

            int_NO = 0
         End If
              
         If sOldRenter <> sNewRenter And sNewRenter <> "" Then
            strDetail = "     รหัสผู้เช่า " & mArray(i, COL.C_RENTER_CODE) & " " & mArray(i, COL.C_RENTER_NAME) & "|"
            dblTextHieght = 0
            Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHieght)
            If (.currentY + (dblTextHieght * 2)) > (.PageHeight - .MarginBottom) Then
               .NewPage
            End If
                  
            Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
            .StartTable
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj("<100|;", strDetail, pcol, "")
            Call .TableCell(True, tcFontBold, 1, 1)
            .EndTable
         End If
               
         If mArray(i, COL.C_ORDER_NO) = "1" Then
            int_NO = int_NO + 1
            strDetail = int_NO & "|" & mArray(i, COL.C_RENT_YEAR_MONTH) & "|" & mArray(i, COL.C_DOC_DATE) & "|" & mArray(i, COL.C_DOC_NO) & "|" & mArray(i, COL.C_SK_DOC_NO) & "|" & mArray(i, COL.C_SK_DOC_DATE) & "|" & mArray(i, COL.C_REF_DOC_NO) & "|" & mArray(i, COL.C_W_AMT) & "|" & mArray(i, COL.C_C_AMT) & "|" & mArray(i, COL.C_V_AMT) & "|" & mArray(i, COL.C_O_AMT) & "|" & mArray(i, COL.C_S_AMT) & "|" & mArray(i, COL.C_VAT_AMT) & "|" & mArray(i, COL.C_TOTAL_AMT) & "|" & mArray(i, COL.C_RECEIVE_AMT) & "|" & mArray(i, COL.C_DEBT_AMT) & "|" & mArray(i, COL.C_OVER_AMT)
                  
            dblTextHieght = 0
            Call CalTable(mvsp, pcol, DETAIL_FORMAT, strDetail, dblTextHieght)
            If mArray(i + 1, COL.C_ORDER_NO) <> "1" And (.currentY + (dblTextHieght * 2)) > (.PageHeight - .MarginBottom) Then
               .NewPage
            End If
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "|||0.8|||||||||||||")
   
         Else
            If mArray(i, COL.C_ORDER_NO) = "2" Then
               strDetail = "||||||รวม  |"
            Else
               strDetail = "||||||รวมผู้ให้เช่า " & mArray(i, COL.C_RENT_ORG_CODE) & "  " & mArray(i, COL.C_RENT_ORG_NAME) & "|"
            End If
                  
            strDetail = strDetail & mArray(i, COL.C_W_AMT) & "|" & mArray(i, COL.C_C_AMT) & "|" & mArray(i, COL.C_V_AMT) & "|" & _
                                                      mArray(i, COL.C_O_AMT) & "|" & mArray(i, COL.C_S_AMT) & "|" & mArray(i, COL.C_VAT_AMT) & "|" & _
                                                      mArray(i, COL.C_TOTAL_AMT) & "|" & mArray(i, COL.C_RECEIVE_AMT) & "|" & _
                                                      mArray(i, COL.C_DEBT_AMT) & "|" & mArray(i, COL.C_OVER_AMT)
                                    
            Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
            .StartTable
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
            Call .TableCell(True, tcFontBold, 1, 4)
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 17)
            .EndTable
         End If
            
         sOldRenter = sNewRenter
         sOldOrg = sNewOrg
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

