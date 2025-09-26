VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR205"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Implements clsReport

Private Const TITLE_NAME As String = "รายงานสรุปรายละเอียดเปรียบเทียบการแจ้งหนี้ค่าเช่าและการรับชำระเงิน"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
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
Private SCREEN_ID As String
Private MODULE_NAME As String
Dim strPrint As String
Dim pcol() As Long
Dim OldEQTypeCode As String
Dim OldRentCode As String
Private sRentOrgName As String
Private isLastPage As Boolean

'====== เก็บค่าผลรวม ======
Private totInvAmt As Double
Private totRcpAmt As Double
Private totRecoupAmt As Double
Private totDebitAmt As Double
Private totCreditAmt As Double

Private Enum COL
   C_RENT_ORG_NAME
   C_RENTER_FULLNAME
   C_RENT_MONTH_NAME
   C_INV_DOC_NO
   C_INV_DOC_DATE
   C_DOC_NO
   C_DOC_DATE
   C_INV_AMT
   C_RCP_AMT
   C_RECOUP_AMT
   C_DEBT_AMT
   C_OVER_AMT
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
   
   mvsp.CancelPrintFile = mvsp.SaveFile And Not isLastPage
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
      
      sHeader1 = "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง"
      sHeader2 = TITLE_NAME
      sHeader3 = sRentOrgName
      Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<23|^52|>25;", fmtHeader2:="<23|^52|>25;", fmtHeader3:="<23|^52|>25;")

'      HEAD_FORMAT = "<23|^52|>25;"
'
'      Call .AddTable(HEAD_FORMAT, "", "|เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|", pcol())
'
'      .StartTable
'
'      strPrint = "|" & TITLE_NAME
'
'      strPrint = strPrint & "|วันที่พิมพ์: " & GetServerUserDate(True)
'
'      Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
'      Call .TableCell(False, tcFontBold, 1, 3)
'      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
'      .EndTable
      
'      strPrint = "|" & sRentOrgName & "|"
'      Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      Call .FreeLine
      strPrint = "เงื่อนไข: ปีงบประมาณ: " & mParam("BUDGET_YEAR")
      
      '      If mParam("RENT_ORG_CODE_FR") <> "" Then
      '         If mParam("RENT_ORG_CODE_FR") = mParam("RENT_ORG_CODE_TO") Then
      '            strPrint = strPrint & ", ศูนย์ฯ ผู้ให้เช่า: " & mParam("RENT_ORG_CODE_FR") & " " & _
      '                    mParam("RENT_ORG_NAME_FR")
      '         Else
      '            strPrint = strPrint & ", ศูนย์ฯ ผู้ให้เช่า: " & mParam("RENT_ORG_CODE_FR") & " ถึง " _
      '                    & mParam("RENT_ORG_CODE_TO")
      '         End If
      '      End If
      
      If mParam("RENTER_CODE_FROM") <> "" Then
         If mParam("RENTER_CODE_FROM") = mParam("RENTER_CODE_TO") Then
            strPrint = strPrint & ", ผู้เช่า: " & mParam("RENTER_CODE_FROM") & " " & mParam( _
               "RENTER_NAME_FROM")
         Else
            strPrint = strPrint & ", ผู้เช่า: " & mParam("RENTER_CODE_FROM") & " ถึง " & mParam( _
               "RENTER_CODE_TO")
         End If
      End If
      
      If mParam("RENT_YYYY_MM_FR") <> "" Then
         If mParam("RENT_YYYY_MM_FR") = mParam("RENT_YYYY_MM_TO") Then
            strPrint = strPrint & ", ค่าเช่าประจำเดือน / ปี: " & mParam("RENT_YY_MM_NAME_FR")
         Else
            strPrint = strPrint & ", ค่าเช่าประจำเดือน / ปี: " & mParam("RENT_YY_MM_NAME_FR") & _
               " ถึง " & mParam("RENT_YY_MM_NAME_TO")
         End If
      End If
      
      If mParam("DATE_FROM") <> gConstMskDate Then
         strPrint = strPrint & ", ตั้งแต่วันที่: " & mParam("DATE_FROM") & " ถึง " & mParam( _
            "DATE_TO")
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
   Dim tmpCurY As Double

   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
   
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = False
      
      tbdTemp = .TableBorder
      .TableBorder = tbColumns
      
      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 11)
      tmpCurY = .currentY

      strPrint = "ลำดับที่|รายละเอียดการแจ้งหนี้||||||จำนวนเงิน|จำนวนเงินที่|ค้างชำระ|ชำระเกิน/ลดหนี้"
      
      Call .AddExportCol("รหัสศูนย์ฯ|รหัสศูนย์ฯ|")
      Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol(), "")
      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 2, 2)
      
      strPrint = "|ค่าเช่า" & vbCrLf & "เดือน/ปี|วันที่แจ้งหนี้|เลขที่เอกสารแจ้งหนี้|วันทีหนังสือ|เลขที่หนังสือ|จำนวนเงิน|ที่ชำระทั้งสิ้น|ที่หักกลบลบหนี้||"
      
      Call .AddExportCol("ผู้ให้เช่า|ผู้เช่า|")
      Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol(), "")
      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 11)
      Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 1, tmpCurY, .currentY)
   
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
   Dim i As Long
   Dim strPrint As String
   Dim pcol() As Long
   Dim cls As clsPipeData
   Dim strMoney() As String

   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK", mParam("ORG_TASK")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_FR", mParam("RENT_ORG_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_TO", mParam("RENT_ORG_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YYYY_MM_FR", mParam("RENT_YYYY_MM_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YYYY_MM_TO", mParam("RENT_YYYY_MM_TO")) Then GoTo BEFORE_EXIT
   
   If mParam("RENTER_CODE_FROM") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_FR", mParam("RENTER_CODE_FROM")) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_TO", mParam("RENTER_CODE_TO")) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("RENTER_TYPE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", mParam("RENTER_TYPE")) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("DATE_FROM") <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DATE_FROM", DateDMY2YMD(mParam("DATE_FROM"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "DATE_TO", DateDMY2YMD(mParam("DATE_TO"))) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "A2_RepACCR205", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, row_count))

   Set cls = New clsPipeData
   
   With cls
   
      If Not .Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
      Call .SetValue(COL.C_RENT_ORG_NAME, "RENT_ORG_NAME")
      Call .SetValue(COL.C_RENTER_FULLNAME, "RENTER_FULLNAME")
      Call .SetValue(COL.C_RENT_MONTH_NAME, "RENT_MONTH_NAME")
      Call .SetValue(COL.C_INV_DOC_NO, "INV_DOC_NO")
      Call .SetValue(COL.C_INV_DOC_DATE, "INV_DOC_DATE")
      Call .SetValue(COL.C_DOC_NO, "DOC_NO")
      Call .SetValue(COL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(COL.C_INV_AMT, "INV_AMT")
      Call .SetValue(COL.C_RCP_AMT, "RCP_AMT")
      Call .SetValue(COL.C_RECOUP_AMT, "RECOUP_AMT")
      Call .SetValue(COL.C_DEBT_AMT, "DEBT_AMT")
      Call .SetValue(COL.C_OVER_AMT, "OVER_AMT")
         
      sRentOrgName = ""
   
      Call mArray.Init(COL.C_COUNT)
      For i = 0 To RowCount - 1
         pData(COL.C_RENT_ORG_NAME) = .GetValue(COL.C_RENT_ORG_NAME)
         pData(COL.C_RENTER_FULLNAME) = Trim$(.GetValue(COL.C_RENTER_FULLNAME))
         pData(COL.C_RENT_MONTH_NAME) = Trim$(.GetValue(COL.C_RENT_MONTH_NAME))
         pData(COL.C_INV_DOC_NO) = .GetValue(COL.C_INV_DOC_NO)
         pData(COL.C_INV_DOC_DATE) = ThaiDate(.GetValue(COL.C_INV_DOC_DATE))
         pData(COL.C_DOC_NO) = .GetValue(COL.C_DOC_NO)
         pData(COL.C_DOC_DATE) = ThaiDate(.GetValue(COL.C_DOC_DATE))
         pData(COL.C_INV_AMT) = Format_Money(.GetValue(COL.C_INV_AMT))
         pData(COL.C_RCP_AMT) = Format_Money(.GetValue(COL.C_RCP_AMT))
         pData(COL.C_RECOUP_AMT) = Format_Money(.GetValue(COL.C_RECOUP_AMT))
         pData(COL.C_DEBT_AMT) = Format_Money(.GetValue(COL.C_DEBT_AMT))
         pData(COL.C_OVER_AMT) = Format_Money(.GetValue(COL.C_OVER_AMT))
               
         mArray.Add pData
      Next i

   End With
   
   If mArray.ItemCount > 0 Then
      sRentOrgName = mArray(1, COL.C_RENT_ORG_NAME)
   Else
      sRentOrgName = ""
   End If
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
   Dim dblAmt As Double
   Dim strDetail As String
   Dim strTmpCode As String
   Dim lngNO As Long
   Dim dblTextHieght As Double
   Dim oldRentOrgName As String

   '====== เก็บค่าผลรวมแยกตามผู้เช่า ===========
   Dim invAmt As Double
   Dim rcpAmt As Double
   Dim recoupAmt As Double
   Dim debitAmt As Double
   Dim creditAmt As Double

   Dim COLUMN_FORMAT3 As String

   Dim sExpCol As String

   Operate = False
   With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = " ^5|^7| ^7|<12|^7|<14|>11|>11|>11|>11|>11;"
      COLUMN_FORMAT = " ^5|^58| ^0|^0|^0|^0|^0|^11|^11|^11|^!11;"
      COLUMN_FORMAT2 = "^5|^7| ^7|^12|^7|^14|^11|^11|^11|^11|^!11;"
      COLUMN_FORMAT3 = ">52|^0|^0|^0|^0|^0|>11|>11|>11|>11|>!11;"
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
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      lngNO = 0
      strTmpCode = ""
      sRentOrgName = mArray(1, COL.C_RENT_ORG_NAME)
      oldRentOrgName = mArray(1, COL.C_RENT_ORG_NAME)
      invAmt = 0
      rcpAmt = 0
      recoupAmt = 0
      debitAmt = 0
      creditAmt = 0
      totInvAmt = 0
      totRcpAmt = 0
      totRecoupAmt = 0
      totDebitAmt = 0
      totCreditAmt = 0
         
      For i = 1 To mArray.ItemCount
         sRentOrgName = mArray(i, COL.C_RENT_ORG_NAME)
            
         sExpCol = Join$(Array(sRentOrgName, mArray(i, COL.C_RENTER_FULLNAME)), "|")
            
         '======== ผู้เช่าเปลี่ยน ===========================
         If strTmpCode <> mArray(i, COL.C_RENTER_FULLNAME) Then
            '====== วาดบรรทัดผลรวมของผู้เช่าก่อนหน้า =========
            If Not strTmpCode = "" Then
               .FontBold = True
               sExpCol = "||"
               strDetail = "รวม " & strTmpCode & "||||||" & Format_Money(str(invAmt)) & "|" & Format_Money(str(rcpAmt)) & "|" & _
                  Format_Money(str(recoupAmt)) & "|" & Format_Money(str(debitAmt)) & "|" & Format_Money(str(creditAmt))
                 
                
                dblTextHieght = 0
                Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHieght)
                If (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
                   .NewPage
                End If
                
                .StartTable
                    Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT3, 1, 11)
                    Call .AddExportCol(sExpCol)
                    Call .AddTable_MAdj(COLUMN_FORMAT3, strDetail, pcol, "")
                    Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 11)
                    Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT3, 1, 11)
                .EndTable
                              
               invAmt = 0
               rcpAmt = 0
               recoupAmt = 0
               debitAmt = 0
               creditAmt = 0
            End If
         End If
         
         sExpCol = Join$(Array(sRentOrgName, mArray(i, COL.C_RENTER_FULLNAME)), "|")
         
         '======== ศูนย์ ผู้ให้เช่าเปลี่ยน ===========================
         If oldRentOrgName <> sRentOrgName Then
            '==== วาดบรรทัดรวมและขึ้นหน้าใหม่ ============
            If Not oldRentOrgName = "" Then
               .FontBold = True
               sExpCol = "||"
               strDetail = "รวมทั้งสิ้น||||||" & Format_Money(str(totInvAmt)) & "|" & Format_Money(str(totRcpAmt)) & "|" & _
                  Format_Money(str(totRecoupAmt)) & "|" & Format_Money(str(totDebitAmt)) & "|" & Format_Money(str(totCreditAmt))
   
                dblTextHieght = 0
                Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHieght)
                If (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
                   .NewPage
                End If
               
                .StartTable
                    Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT3, 1, 11)
                    Call .AddExportCol(sExpCol)
                    Call .AddTable_MAdj(COLUMN_FORMAT3, strDetail, pcol, "")
                    Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 11)
                    Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT3, 1, 11)
                .EndTable
                
               totInvAmt = 0
               totRcpAmt = 0
               totRecoupAmt = 0
               totDebitAmt = 0
               totCreditAmt = 0
            End If
            .NewPage
         End If
         
        sExpCol = Join$(Array(sRentOrgName, mArray(i, COL.C_RENTER_FULLNAME)), "|")

         '======== ผู้เช่าเปลี่ยน ===========================
         If strTmpCode <> mArray(i, COL.C_RENTER_FULLNAME) Then
            '====== วาดหัวของผู้เช่าใหม่ =========
            .FontBold = G_FONTBOLDDETAIL
            sExpCol = "|"
            strDetail = "ผู้เช่า " & mArray(i, COL.C_RENTER_FULLNAME) & "|"
            dblTextHieght = 0
            Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHieght)
            If (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
               .NewPage
            End If
                  
            Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
                  
            .StartTable
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj("<100|;", strDetail, pcol, "")
            Call .TableCell(True, tcFontUnderline, 1, 1)
            .EndTable
            strTmpCode = mArray(i, COL.C_RENTER_FULLNAME)
            lngNO = 0
         End If
            
        sExpCol = Join$(Array(sRentOrgName, mArray(i, COL.C_RENTER_FULLNAME)), "|")
     
         .FontBold = G_FONTBOLDDETAIL
         lngNO = lngNO + 1
         strDetail = lngNO & "|" & mArray(i, COL.C_RENT_MONTH_NAME) & "|" & mArray(i, COL.C_INV_DOC_DATE) & "|" & mArray(i, COL.C_INV_DOC_NO) & "|" & _
            mArray(i, COL.C_DOC_DATE) & "|" & mArray(i, COL.C_DOC_NO) & "|" & _
            mArray(i, COL.C_INV_AMT) & "|" & mArray(i, COL.C_RCP_AMT) & "|" & mArray(i, COL.C_RECOUP_AMT) & "|" & _
            mArray(i, COL.C_DEBT_AMT) & "|" & mArray(i, COL.C_OVER_AMT)

         Call .AddExportCol(sExpCol)
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
            
         '============ ผลรวมตามผู้เช่า =====================================
         invAmt = invAmt + val(Unformat_Money(mArray(i, COL.C_INV_AMT)))
         rcpAmt = rcpAmt + val(Unformat_Money(mArray(i, COL.C_RCP_AMT)))
         recoupAmt = recoupAmt + val(Unformat_Money(mArray(i, COL.C_RECOUP_AMT)))
         debitAmt = debitAmt + val(Unformat_Money(mArray(i, COL.C_DEBT_AMT)))
         creditAmt = creditAmt + val(Unformat_Money(mArray(i, COL.C_OVER_AMT)))
         '============ ผลรวมตามศูนย์ ผู้ให้เช่า =====================================
         totInvAmt = totInvAmt + val(Unformat_Money(mArray(i, COL.C_INV_AMT)))
         totRcpAmt = totRcpAmt + val(Unformat_Money(mArray(i, COL.C_RCP_AMT)))
         totRecoupAmt = totRecoupAmt + val(Unformat_Money(mArray(i, COL.C_RECOUP_AMT)))
         totDebitAmt = totDebitAmt + val(Unformat_Money(mArray(i, COL.C_DEBT_AMT)))
         totCreditAmt = totCreditAmt + val(Unformat_Money(mArray(i, COL.C_OVER_AMT)))
            
         oldRentOrgName = sRentOrgName
      Next i
      
      .FontBold = True
      sExpCol = "||"
      strDetail = "รวม " & strTmpCode & "||||||" & Format_Money(str(invAmt)) & "|" & Format_Money(str(rcpAmt)) & "|" & _
                           Format_Money(str(recoupAmt)) & "|" & Format_Money(str(debitAmt)) & "|" & Format_Money(str(creditAmt))
         
        dblTextHieght = 0
        Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHieght)
        If (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
           .NewPage
        End If
      
      .StartTable
            Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT3, 1, 11)
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj(COLUMN_FORMAT3, strDetail, pcol, "")
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 11)
            Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT3, 1, 11)
      .EndTable
                  
      strDetail = "รวมทั้งสิ้น||||||" & Format_Money(str(totInvAmt)) & "|" & Format_Money(str(totRcpAmt)) & "|" & _
         Format_Money(str(totRecoupAmt)) & "|" & Format_Money(str(totDebitAmt)) & "|" & Format_Money(str(totCreditAmt))
         
        dblTextHieght = 0
        Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHieght)
        If (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
             .NewPage
        End If
        
      .StartTable
            Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT3, 1, 11)
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj(COLUMN_FORMAT3, strDetail, pcol, "")
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 11)
            Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT3, 1, 11)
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
