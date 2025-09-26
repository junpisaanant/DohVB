VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR202"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME = "รายงานรายละเอียดใบแจ้งหนี้ค่าเช่า"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT  As String
Private DETAIL_FORMAT_AMT As String
Private newRentOrgName As String
Private newRenterName As String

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

Private Enum COL
   C_RENT_ORG_CODE
   C_RENT_ORG_NAME
   C_RENTER_CODE
   C_RENTER_NAME
   C_RENT_MONTH_NAME
   C_DOC_DATE
   C_DOC_NO
   C_SK_DOC_NO
   C_SK_DOC_DATE
   C_REF_DOC_NO
   C_TYPE_CODE
   C_INV_AMT
   C_RCP_DATE
   C_RCP_NO
   C_RCP_AMT
   C_RECEIVE_AMT
   C_GF15_NO
   C_SEND_TREASURY_ID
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

   Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 13)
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
   
   Dim sDelimitterChar As String
   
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
      
      Call .AddTable(HEAD_FORMAT, "", "|" & TITLE_NAME & "|", pcol())
      
      .StartTable
      strPrint = "|ค่าเช่าประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
      strPrint = strPrint & "|วันที่พิมพ์: " & GetServerUserDate(True)
      Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
      Call .TableCell(False, tcFontBold, 1, 3)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)

      .EndTable
      
      strPrint = "|ศูนย์ฯ ผู้ให้เช่า " & newRentOrgName & "|"
      Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
      
      Call .FreeLine
      .FontSize = G_FONTSIZETOP - 5
      .FontBold = False
      strPrint = "เงื่อนไข: ศูนย์ฯ ผู้ให้เช่า "
      If (mParam("RENT_ORG_CODE_TO") <> "") And (mParam("RENT_ORG_CODE_TO") <> mParam( _
         "RENT_ORG_CODE_FR")) Then
         strPrint = strPrint & Format_Org(mParam("RENT_ORG_CODE_FR")) & " ถึง " & Format_Org( _
            mParam("RENT_ORG_CODE_TO"))
      Else
         strPrint = strPrint & Format_Org(mParam("RENT_ORG_CODE_FR")) & " " & mParam( _
            "RENT_ORG_NAME_FR")
      End If
      
      If mParam("JR_RCP_BG_YEAR") <> "" Then
         strPrint = strPrint & ", ปีงบฯ ที่เงินเข้ากระทรวงการคลัง " & mParam("JR_RCP_BG_YEAR")
      End If
      
      strPrint = strPrint & ", ประเภทผู้เช่า " & mParam("RENTER_TYPE_NAME")
      
      If mParam("RENTER_CODE_FR") <> "" Then
         strPrint = strPrint & ", ผู้เช่า "
         If (mParam("RENTER_CODE_TO") <> "") And (mParam("RENTER_CODE_TO") <> mParam( _
            "RENTER_CODE_FR")) Then
            strPrint = strPrint & mParam("RENTER_CODE_FR") & "-" & mParam("RENTER_CODE_TO")
         Else
            strPrint = strPrint & mParam("RENTER_CODE_FR") & " " & mParam("RENTER_NAME_FR")
         End If
      End If
      
      If mParam("DATE_FROM") <> "" And mParam("DATE_FROM") <> gConstMskDate Then
         strPrint = strPrint & ", วันที่แจ้งหนี้ "
         If (mParam("DATE_TO") <> "") And (mParam("DATE_TO") <> mParam("DATE_FROM")) Then
            strPrint = strPrint & mParam("DATE_FROM") & "-" & mParam("DATE_TO")
         Else
            strPrint = strPrint & mParam("DATE_FROM")
         End If
      End If
      
      If mParam("SK_DATE_FR") <> "" And mParam("SK_DATE_FR") <> gConstMskDate Then
         strPrint = strPrint & ", วันทีหนังสือ "
         If (mParam("SK_DATE_TO") <> "") And (mParam("SK_DATE_TO") <> mParam("SK_DATE_FR")) Then
            strPrint = strPrint & mParam("SK_DATE_FR") & "-" & mParam("SK_DATE_TO")
         Else
            strPrint = strPrint & mParam("SK_DATE_FR")
         End If
      End If
      
      strPrint = strPrint & ", ประเภทงาน " & mParam("ORG_TASK_NAME")
      
      If mParam("RENT_YYYY_MM_FR") <> "" Then
         strPrint = strPrint & ", ค่าเช่าประจำเดือน / ปี  "
         If (mParam("RENT_YYYY_MM_TO") <> "") And (mParam("RENT_YYYY_MM_TO") <> mParam( _
            "RENT_YYYY_MM_FR")) Then
            strPrint = strPrint & mParam("RENT_YY_MM_NAME_FR") & "-" & mParam("RENT_YY_MM_NAME_TO")
         Else
            strPrint = strPrint & mParam("RENT_YY_MM_NAME_FR")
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

   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER - 1
   mvsp.FontBold = False
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 16)
   strPrint = "|ค่าเช่า|วันที่|เลขที่|เลขที่|ลงวันที่|เอกสารอ้างอิง|รายละเอียด||รายละเอียดการรับชำระ|||รับเงินจาก|เลขที่|ค้างชำระ|ชำระเกิน"
   Call mvsp.AddExportCol("รหัสศูนย์เครื่องจักรกล|รหัสศูนย์เครื่องจักรกล")
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol(), "")
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 10, 10)
   strPrint = "|เดือน/ปี|เอกสาร|เอกสาร|หนังสือ|หนังสือ|เลขที่|การแจ้งหนี้||วันที่ชำระ|เลขที่ใบเสร็จ|จำนวนเงิน|กรมบัญชีกลาง|GF15||"
   Call mvsp.AddExportCol("ผู้ให้เช่า|ผู้เช่า")
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol(), "")
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 16)
   '   Call mvsp.AddTable(COLUMN_FORMAT, "", strPrint, pcol())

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
   Dim rentOrgCode As String
   Dim rentOrgName As String

   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JR_RCP_BG_YEAR", mParam("JR_RCP_BG_YEAR")) Then GoTo BEFORE_EXIT
   ' ===== ศูนย์ฯ ผู้ให้เช่า
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_FR", mParam("RENT_ORG_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_TO", mParam("RENT_ORG_CODE_TO")) Then GoTo BEFORE_EXIT
   ' ===== ผู้เช่า
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", mParam("RENTER_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_FR", mParam("RENTER_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_TO", mParam("RENTER_CODE_TO")) Then GoTo BEFORE_EXIT
   ' ===== วันที่แจ้งหนี้
   If mParam("DATE_FROM") <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DATE_FROM", DateDMY2YMD(mParam("DATE_FROM"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "DATE_TO", DateDMY2YMD(mParam("DATE_TO"))) Then GoTo BEFORE_EXIT
   End If
   ' ===== วันที่หนังสือ
   If Not SASDAddVar(gSaSc, pSASD, "SK_DATE_FR", DateDMY2YMD(mParam("SK_DATE_FR"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SK_DATE_TO", DateDMY2YMD(mParam("SK_DATE_TO"))) Then GoTo BEFORE_EXIT
   ' ===== ประเภทงาน
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK", mParam("ORG_TASK")) Then GoTo BEFORE_EXIT
   ' ===== ค่าเช่าประจำเดือน / ปี
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YYYY_MM_FR", mParam("RENT_YYYY_MM_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YYYY_MM_TO", mParam("RENT_YYYY_MM_TO")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_RepACCR202", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))

   Set cls = New clsPipeData
   With cls
   
      If Not .Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
      
      Call .SetValue(COL.C_RENT_ORG_CODE, "RENT_ORG_CODE")
      Call .SetValue(COL.C_RENT_ORG_NAME, "RENT_ORG_NAME")
      Call .SetValue(COL.C_RENTER_CODE, "RENTER_CODE")
      Call .SetValue(COL.C_RENTER_NAME, "RENTER_NAME")
      Call .SetValue(COL.C_RENT_MONTH_NAME, "RENT_MONTH_NAME")
      Call .SetValue(COL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(COL.C_DOC_NO, "DOC_NO")
      Call .SetValue(COL.C_SK_DOC_NO, "SK_DOC_NO")
      Call .SetValue(COL.C_SK_DOC_DATE, "SK_DOC_DATE")
      Call .SetValue(COL.C_REF_DOC_NO, "REF_DOC_NO")
      Call .SetValue(COL.C_TYPE_CODE, "TYPE_CODE")
      Call .SetValue(COL.C_INV_AMT, "INV_AMT")
      Call .SetValue(COL.C_RCP_DATE, "RCP_DATE")
      Call .SetValue(COL.C_RCP_NO, "RCP_NO")
      Call .SetValue(COL.C_RCP_AMT, "RCP_AMT")
      Call .SetValue(COL.C_RECEIVE_AMT, "RECEIVE_AMT")
      Call .SetValue(COL.C_GF15_NO, "GF15_NO")
      Call .SetValue(COL.C_SEND_TREASURY_ID, "SEND_TREASURY_ID")
   
      Call mArray.Init(COL.C_COUNT)
      For i = 0 To RowCount - 1
         rentOrgCode = .GetValue(COL.C_RENT_ORG_CODE)
         rentOrgName = .GetValue(COL.C_RENT_ORG_NAME)
              
         If i = 0 Then
            newRentOrgName = Format_Org(rentOrgCode) & " " & rentOrgName
         End If
         
         pData(COL.C_RENT_ORG_CODE) = rentOrgCode
         pData(COL.C_RENT_ORG_NAME) = rentOrgName
         pData(COL.C_RENTER_CODE) = .GetValue(COL.C_RENTER_CODE)
         pData(COL.C_RENTER_NAME) = .GetValue(COL.C_RENTER_NAME)
         pData(COL.C_RENT_MONTH_NAME) = ThaiDate(.GetValue(COL.C_RENT_MONTH_NAME))
         pData(COL.C_DOC_DATE) = ThaiDate(.GetValue(COL.C_DOC_DATE))
         pData(COL.C_DOC_NO) = .GetValue(COL.C_DOC_NO)
         pData(COL.C_REF_DOC_NO) = .GetValue(COL.C_REF_DOC_NO)
         pData(COL.C_TYPE_CODE) = .GetValue(COL.C_TYPE_CODE)
         pData(COL.C_INV_AMT) = Format_Money(.GetValue(COL.C_INV_AMT))
         pData(COL.C_RCP_DATE) = ThaiDate(.GetValue(COL.C_RCP_DATE))
         pData(COL.C_RCP_NO) = .GetValue(COL.C_RCP_NO)
         pData(COL.C_RCP_AMT) = Format_Money(.GetValue(COL.C_RCP_AMT))
         pData(COL.C_RECEIVE_AMT) = Format_Money(.GetValue(COL.C_RECEIVE_AMT))
         pData(COL.C_SEND_TREASURY_ID) = .GetValue(COL.C_SEND_TREASURY_ID)
         pData(COL.C_SK_DOC_NO) = .GetValue(COL.C_SK_DOC_NO)
         pData(COL.C_SK_DOC_DATE) = ThaiDate(.GetValue(COL.C_SK_DOC_DATE))
         pData(COL.C_GF15_NO) = .GetValue(COL.C_GF15_NO)
         
         mArray.Add pData
         
      Next i
   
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
   Dim i As Long
   Dim sTmpDocNo As String
   Dim sTmpCode As String
   Dim int_NO As Integer
   Dim dblLine As Double
   Dim strDetail As String
   Dim dblBalanceAmt As Double
   ' รวมตามผู้เช่า
   Dim dblTotalDebtAmt As Double
   Dim dblToTalOverAmt As Double
   Dim dblTextHeight As Double
   Dim dblTotalInvAmt As Double
   Dim dblTotalRcpAmt As Double
   Dim dblTotalSendAmt As Double
   ' รวมตามศูนย์

   Dim sumInvAmt As Double
   Dim sumRcpAmt As Double
   Dim sumSendAmt As Double
   Dim sumDebtAmt As Double
   Dim sumOverAmt As Double

   Dim oldRentOrgName As String
   Dim sOldRenterCode As String
   Dim newRenterCode As String
   
   Dim calcHeight As Double

   Dim tblBorder As Integer
   
   Dim sExpCol As String

   Operate = False
   
   With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = "    !0|^5|^6|<9|<8|^6|<9| ^4|>6| ^6|^9|>6|>7|>7|>6|>!6;"
      DETAIL_FORMAT_AMT = "!0|^0|^0|^0|^0|^0|^0|>47|>6| >0|>15|>6|>7|>7|>6|>!6;"
      COLUMN_FORMAT = "    !0|^5|^6|^9|^8|^6|^9|^10|^0|^21| ^0|^0|^7|^7|^6|^!6;"
      COLUMN_FORMAT2 = "   !0|^5|^6|^9|^8|^6|^9|^10|^0| ^6|^9|^6|^7|^7|^6|^!6;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT - 250
      .MarginRight = G_MARGINRIGHT - 250
      .Orientation = C_ORIENTATION
      Call GetData(errcode)
      
      '///////////////////////////////// StartDoc //////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 1
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbColumns
         
      sTmpDocNo = ""
      sTmpCode = ""
      dblTotalInvAmt = 0
      sumInvAmt = 0
      sumRcpAmt = 0
      sumSendAmt = 0
      sumDebtAmt = 0
      sumOverAmt = 0
      For i = 1 To mArray.ItemCount
         newRentOrgName = Format_Org(mArray(i, COL.C_RENT_ORG_CODE)) & " " & mArray(i, COL.C_RENT_ORG_NAME)
         newRenterCode = mArray(i, COL.C_RENTER_CODE)
         
         sExpCol = mArray(i, COL.C_RENT_ORG_CODE) & "|" & mArray(i, COL.C_RENTER_CODE) & "|"
         
         If i = 1 Then
            sOldRenterCode = newRenterCode
            oldRentOrgName = newRentOrgName
            dblTotalInvAmt = 0
            tblBorder = .TableBorder
            .TableBorder = tbAll
                  
            'วาดชื่อผู้เช่า
            strDetail = "ผู้เช่า: " & mArray(i, COL.C_RENTER_CODE) & "  " & mArray(i, COL.C_RENTER_NAME) & "|"

            dblTextHeight = 0
            Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHeight)
            If (.currentY + dblTextHeight) > .PageHeightBeforeNewPage Then
               .NewPage
            End If
            
            .StartTable
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj("<100|;", strDetail, pcol, "")
            Call .TableCell(True, tcFontBold, 1, 1)
            .EndTable
                  
            .TableBorder = tblBorder
         End If
            
         ' ====== 1  กรณี ผู้เช่าเปลี่ยน
         If sOldRenterCode <> newRenterCode Then
            If dblBalanceAmt > 0 Then
               dblTotalDebtAmt = dblTotalDebtAmt + dblBalanceAmt
            Else
               dblToTalOverAmt = dblToTalOverAmt + dblBalanceAmt
            End If
                     
            tblBorder = .TableBorder
            .TableBorder = tbAll
            strDetail = "|||||||รวมแจ้งหนี้|" & Format_Money(str(Abs(dblTotalInvAmt))) & "||รวมชำระ|" & Format_Money(str(dblTotalRcpAmt)) & "|" & Format_Money(str(dblTotalSendAmt)) & "||" & Format_Money(str(Abs(dblTotalDebtAmt))) & "|" & Format_Money(str(Abs(dblToTalOverAmt)))
                     
            dblTextHeight = 0
            Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHeight)
            If (.currentY + dblTextHeight) > .PageHeightBeforeNewPage Then
               .NewPage
            End If
            .StartTable
            
            sExpCol = mArray(i - 1, COL.C_RENT_ORG_CODE) & "|" & mArray(i - 1, COL.C_RENTER_CODE) & "|"
                     
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 16)
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 16)
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 16)

            .EndTable
                     
            sumInvAmt = sumInvAmt + dblTotalInvAmt
            sumRcpAmt = sumRcpAmt + dblTotalRcpAmt
            sumSendAmt = sumSendAmt + dblTotalSendAmt
            sumDebtAmt = sumDebtAmt + dblTotalDebtAmt
            sumOverAmt = sumOverAmt + dblToTalOverAmt
            dblTotalInvAmt = 0
            dblTotalRcpAmt = 0
            dblTotalSendAmt = 0
            dblTotalDebtAmt = 0
            dblToTalOverAmt = 0
                     
         End If
            
         ' ===== 2 กรณี ศูนย์ผู้ให้เช่าเปลี่ยน
         If oldRentOrgName <> newRentOrgName Then
            strDetail = "|||||||รวมแจ้งหนี้ของศูนย์ฯ " & oldRentOrgName & "|" & Format_Money(str(sumInvAmt)) & "||รวมชำระทั้งสิ้น|" & Format_Money(str(sumRcpAmt)) & "|" & Format_Money(str(sumSendAmt)) & "||" & Format_Money(str(Abs(sumDebtAmt))) & "|" & Format_Money(str(Abs(sumOverAmt)))
                     
            Call CalTable(mvsp, pcol, DETAIL_FORMAT_AMT, strDetail, calcHeight)
            If (.currentY + calcHeight) > .PageHeightBeforeNewPage Then
               .NewPage
            End If
            
            .StartTable
            
            sExpCol = mArray(i - 1, COL.C_RENT_ORG_CODE) & "||"
                     
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 16)
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 16)
            .EndTable
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 16)
            .currentY = .currentY + 100
            Call DrawUnderline(mvsp, "D", DETAIL_FORMAT_AMT, 9)
            Call DrawUnderline(mvsp, "D", DETAIL_FORMAT_AMT, 10, 16)
            .currentY = dblLine
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 16)

            sumInvAmt = 0
            sumRcpAmt = 0
            sumSendAmt = 0
            sumDebtAmt = 0
            sumOverAmt = 0
            dblTotalInvAmt = 0
            dblTotalRcpAmt = 0
            dblTotalSendAmt = 0
            dblTotalDebtAmt = 0
            dblToTalOverAmt = 0
                     
            If i <> mArray.ItemCount Then .NewPage
                  
            ' กรณีที่ศูนย์ผู้ให้เช่าเปลี่ยน แต่ผู้เช่าดันเป็นคนเดียวกัน ต้องวาดชื่อผู้เช่าใหม่
            If sOldRenterCode = newRenterCode And i <> mArray.ItemCount Then
               strDetail = "ผู้เช่า: " & mArray(i, COL.C_RENTER_CODE) & "  " & mArray(i, COL.C_RENTER_NAME) & "|"
               
               dblTextHeight = 0
               Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHeight)
               If (.currentY + dblTextHeight) > .PageHeightBeforeNewPage Then
                  .NewPage
               End If
               
               .StartTable
               Call .AddExportCol(sExpCol)
               Call .AddTable_MAdj("<100|;", strDetail, pcol, "")
               Call .TableCell(True, tcFontBold, 1, 1)
               .EndTable
               int_NO = 0
            End If
         End If
            
         '  วาดชื่อผู้เช่า
         If sOldRenterCode <> newRenterCode Then
            strDetail = "ผู้เช่า: " & mArray(i, COL.C_RENTER_CODE) & "  " & mArray(i, COL.C_RENTER_NAME) & "|"
            
            dblTextHeight = 0
            Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHeight)
            If (.currentY + dblTextHeight) > .PageHeightBeforeNewPage Then
               .NewPage
            End If
            
            sExpCol = mArray(i, COL.C_RENT_ORG_CODE) & "|" & mArray(i, COL.C_RENTER_CODE) & "|"
            
            .StartTable
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj("<100|;", strDetail, pcol, "")
            Call .TableCell(True, tcFontBold, 1, 1)
            .EndTable

            .TableBorder = tblBorder
            int_NO = 0
         End If
            
         '========= วาด record ปกติ
         dblTotalRcpAmt = dblTotalRcpAmt + CDbl(Unformat_Money(mArray(i, COL.C_RCP_AMT)))
         dblTotalSendAmt = dblTotalSendAmt + CDbl(Unformat_Money(mArray(i, COL.C_RECEIVE_AMT)))
               
         If mArray(i, COL.C_DOC_NO) <> sTmpDocNo Then '====== 1   เลขที่เอกสารเปลี่ยน
            dblTotalInvAmt = dblTotalInvAmt + CDbl(Unformat_Money(mArray(i, COL.C_INV_AMT)))
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 16)
            int_NO = int_NO + 1
                  
            If dblBalanceAmt > 0 Then
               dblTotalDebtAmt = dblTotalDebtAmt + dblBalanceAmt
            Else
               dblToTalOverAmt = dblToTalOverAmt + dblBalanceAmt
            End If
                  
            If Mid$(mArray(i, COL.C_DOC_NO), 1, 2) = "CC" Or Mid$(mArray(i, COL.C_DOC_NO), 1, 2) = "CN" Then
               dblBalanceAmt = 0
            Else
               dblBalanceAmt = CDbl(Unformat_Money(mArray(i, COL.C_INV_AMT))) - CDbl(Unformat_Money(mArray(i, COL.C_RECEIVE_AMT)))
            End If
                                    
            mArray(i, COL.C_INV_AMT) = Format_Money(Unformat_Money(mArray(i, COL.C_INV_AMT)))
            strDetail = "|" & mArray(i, COL.C_RENT_MONTH_NAME) & "|" & mArray(i, COL.C_DOC_DATE) & "|" & mArray(i, COL.C_DOC_NO) & "|" & mArray(i, COL.C_SK_DOC_NO) & "|" & mArray(i, COL.C_SK_DOC_DATE) & "|" & mArray(i, COL.C_REF_DOC_NO) & "|" & mArray(i, COL.C_TYPE_CODE) & "|" & mArray(i, COL.C_INV_AMT) & "|" & mArray(i, COL.C_RCP_DATE) & "|" & mArray(i, COL.C_RCP_NO) & "|" & mArray(i, COL.C_RCP_AMT) & "|" & mArray(i, COL.C_RECEIVE_AMT) & "|" & mArray(i, COL.C_GF15_NO) & "|"
                                
            If dblBalanceAmt > 0 Then 'ค้างชำระ
               strDetail = strDetail & Format_Money(str(dblBalanceAmt)) & "|-"
            Else 'ชำระเกิน
               strDetail = strDetail & "-|" & Format_Money(str(Abs(dblBalanceAmt)))
            End If
                  
            dblTextHeight = 0
            Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHeight)
            If i + 1 = mArray.ItemCount And (.currentY + (dblTextHeight * 3)) > (.PageHeight - .MarginBottom) Then
               .NewPage
            End If
            
            sExpCol = mArray(i, COL.C_RENT_ORG_CODE) & "|" & mArray(i, COL.C_RENTER_CODE) & "|"
         
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "||||0.8||0.8|||||||||")
            sTmpDocNo = mArray(i, COL.C_DOC_NO)
            sTmpCode = mArray(i, COL.C_TYPE_CODE)
      
         Else '====== 2  เลขที่เอกสารไม่เปลี่ยน กรณี 1 ใบแจ้งหนี้ มี 2 รหัส
            If sTmpCode <> mArray(i, COL.C_TYPE_CODE) Then ' ====== 2.1
               dblTotalInvAmt = dblTotalInvAmt + CDbl(Unformat_Money(mArray(i, COL.C_INV_AMT)))
               If dblBalanceAmt > 0 Then
                  dblTotalDebtAmt = dblTotalDebtAmt + dblBalanceAmt
               Else
                  dblToTalOverAmt = dblToTalOverAmt + dblBalanceAmt
               End If
                           
               If Mid$(mArray(i, COL.C_DOC_NO), 1, 2) = "CC" Then
                  dblBalanceAmt = 0
               Else
                  dblBalanceAmt = CDbl(Unformat_Money(mArray(i, COL.C_INV_AMT))) - CDbl(Unformat_Money(mArray(i, COL.C_RECEIVE_AMT)))
               End If
                                          
               mArray(i, COL.C_INV_AMT) = Format_Money(Unformat_Money(mArray(i, COL.C_INV_AMT)))
               Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 8, 16)
               strDetail = "|||||||" & mArray(i, COL.C_TYPE_CODE) & "|" & mArray(i, COL.C_INV_AMT) & "|" & mArray(i, COL.C_RCP_DATE) & "|" & mArray(i, COL.C_RCP_NO) & "|" & mArray(i, COL.C_RCP_AMT) & "|" & mArray(i, COL.C_RECEIVE_AMT) & "|" & mArray(i, COL.C_GF15_NO) & "|"
                           
               If dblBalanceAmt > 0 Then 'ค้างชำระ
                  strDetail = strDetail & Format_Money(str(dblBalanceAmt)) & "|-"
               Else 'ชำระเกิน
                  strDetail = strDetail & "-|" & Format_Money(str(Abs(dblBalanceAmt)))
               End If
                           
               dblTextHeight = 0
               Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHeight)
               If i + 1 = mArray.ItemCount And (.currentY + (dblTextHeight * 2)) > (.PageHeight - .MarginBottom) Then
                  .NewPage
               End If
               
               sExpCol = mArray(i, COL.C_RENT_ORG_CODE) & "|" & mArray(i, COL.C_RENTER_CODE) & "|"
               
               Call .AddExportCol(sExpCol)
               Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
               sTmpCode = mArray(i, COL.C_TYPE_CODE)
                  
            Else ' ====== 2.2
               If Mid$(mArray(i, COL.C_DOC_NO), 1, 2) = "CC" Then
                  dblBalanceAmt = 0
               Else
                  dblBalanceAmt = dblBalanceAmt - CDbl(Unformat_Money(mArray(i, COL.C_RECEIVE_AMT)))
               End If
                     
               Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 10, 16)
               strDetail = "|||||||||" & mArray(i, COL.C_RCP_DATE) & "|" & mArray(i, COL.C_RCP_NO) & "|" & mArray(i, COL.C_RCP_AMT) & "|" & mArray(i, COL.C_RECEIVE_AMT) & "|" & mArray(i, COL.C_GF15_NO) & "|"
                        
               If dblBalanceAmt > 0 Then 'ค้างชำระ
                  strDetail = strDetail & Format_Money(str(dblBalanceAmt)) & "|-"
               Else 'ชำระเกิน
                  strDetail = strDetail & "-|" & Format_Money(str(Abs(dblBalanceAmt)))
               End If
                        
               dblTextHeight = 0
               Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHeight)
               If i + 1 = mArray.ItemCount And (.currentY + (dblTextHeight * 2)) > (.PageHeight - .MarginBottom) Then
                  .NewPage
               End If
               
               sExpCol = mArray(i, COL.C_RENT_ORG_CODE) & "|" & mArray(i, COL.C_RENTER_CODE) & "|"
               
               Call .AddExportCol(sExpCol)
               Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
            End If
         End If
      
         dblLine = .currentY
      
         '===== กรณี record สุดท้าย
         If i = mArray.ItemCount Then
            If dblBalanceAmt > 0 Then
               dblTotalDebtAmt = dblTotalDebtAmt + dblBalanceAmt
            Else
               dblToTalOverAmt = dblToTalOverAmt + dblBalanceAmt
            End If
                     
            tblBorder = .TableBorder
            .TableBorder = tbAll
            strDetail = "|||||||รวมแจ้งหนี้|" & Format_Money(str(dblTotalInvAmt)) & "||รวมชำระ|" & Format_Money(str(dblTotalRcpAmt)) & "|" & Format_Money(str(dblTotalSendAmt)) & "||" & Format_Money(str(Abs(dblTotalDebtAmt))) & "|" & Format_Money(str(Abs(dblToTalOverAmt)))
                     
            dblTextHeight = 0
            Call CalTable(mvsp, pcol, DETAIL_FORMAT_AMT, strDetail, dblTextHeight)
            If (.currentY + dblTextHeight) > .PageHeightBeforeNewPage Then
               .NewPage
            End If
            
            sExpCol = mArray(i, COL.C_RENT_ORG_CODE) & "|" & mArray(i - 1, COL.C_RENTER_CODE) & "|"
            
            .StartTable
                     
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 16)
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 16)
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 16)

            .EndTable
                     
            sumInvAmt = sumInvAmt + dblTotalInvAmt
            sumRcpAmt = sumRcpAmt + dblTotalRcpAmt
            sumSendAmt = sumSendAmt + dblTotalSendAmt
            sumDebtAmt = sumDebtAmt + dblTotalDebtAmt
            sumOverAmt = sumOverAmt + dblToTalOverAmt
            dblTotalInvAmt = 0
            dblTotalRcpAmt = 0
            dblTotalSendAmt = 0
            dblTotalDebtAmt = 0
            dblToTalOverAmt = 0
      
            strDetail = "|||||||รวมแจ้งหนี้ของศูนย์ฯ " & oldRentOrgName & "|" & Format_Money(str(sumInvAmt)) & "||รวมชำระทั้งสิ้น|" & Format_Money(str(sumRcpAmt)) & "|" & Format_Money(str(sumSendAmt)) & "||" & Format_Money(str(Abs(sumDebtAmt))) & "|" & Format_Money(str(Abs(sumOverAmt)))
                     
            dblTextHeight = 0
            Call CalTable(mvsp, pcol, DETAIL_FORMAT_AMT, strDetail, dblTextHeight)
            If (.currentY + dblTextHeight) > .PageHeightBeforeNewPage Then
               .NewPage
            End If
            
            sExpCol = mArray(i, COL.C_RENT_ORG_CODE) & "||"
            
            .StartTable
                     
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 16)
            
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 16)
            .EndTable
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 16)
            .currentY = .currentY + 100
            Call DrawUnderline(mvsp, "D", DETAIL_FORMAT_AMT, 9)
            Call DrawUnderline(mvsp, "D", DETAIL_FORMAT_AMT, 10, 16)
            .currentY = dblLine
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 16)

            sumInvAmt = 0
            sumRcpAmt = 0
            sumSendAmt = 0
            sumDebtAmt = 0
            sumOverAmt = 0
            dblTotalInvAmt = 0
            dblTotalRcpAmt = 0
            dblTotalSendAmt = 0
            dblTotalDebtAmt = 0
            dblToTalOverAmt = 0
         End If
      
         sOldRenterCode = newRenterCode
         oldRentOrgName = newRentOrgName
            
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

