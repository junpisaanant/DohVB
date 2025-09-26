VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR204"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport

Private Const TITLE_NAME As String = "รายงานจำนวนวันเฉลี่ยการเรียกเก็บเงิน"
Private Const C_ORIENTATION = orLandscape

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
Private SCREEN_ID As String
Private MODULE_NAME As String
Dim strprint As String
Dim pcol() As Long
Dim OldEQTypeCode As String
Dim OldRentCode As String
Private sRentOrgName As String

Private isLastPage As Boolean

Private Enum COL
   C_RENT_ORG_NAME
   C_RENTER_NAME
   C_SEND_DATE
   C_INV_DOC_NO
   C_INV_DOC_DATE
   C_INV_AMT
   C_DIF_INV_DAY
   C_SK_DOC_NO
   C_SK_DOC_DATE
   C_DUE_DATE
   C_DIF_DUE_DAY
   C_PAY_DATE
   C_DIF_PAY_DAY
   C_OVERDUE_DAY
   C_SEND_TREASURY_DATE
   C_SEND_AMT
   C_DIF_SEND_TR_DAY
   C_REC_COUNT ' For Total Row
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
      
   mvsp.CancelPrintFile = Not isLastPage 'False => True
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
         mvsp.CancelPrintFile = True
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
      strprint = "|" & sRentOrgName
      strprint = strprint & "|วันที่พิมพ์: " & GetServerUserDate(True)
      Call .AddTable(HEAD_FORMAT, "", strprint, pcol())
      Call .TableCell(False, tcFontBold, 1, 3)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
     
      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      strprint = "เงื่อนไข: ปีงบประมาณ: " & mParam("BUDGET_YEAR")
      
      If mParam("RENT_ORG_CODE_FR") <> "" Then
         If mParam("RENT_ORG_CODE_FR") = mParam("RENT_ORG_CODE_TO") Then
            strprint = strprint & ", ศูนย์ฯ ผู้ให้เช่า: " & Format_Org(mParam("RENT_ORG_CODE_FR")) & " " & mParam("RENT_ORG_NAME_FR")
         Else
            strprint = strprint & ", ศูนย์ฯ ผู้ให้เช่า: " & Format_Org(mParam("RENT_ORG_CODE_FR")) & " ถึง " & Format_Org(mParam("RENT_ORG_CODE_TO"))
         End If
      End If
      
      If mParam("RENTER_CODE_FROM") <> "" Then
         If mParam("RENTER_CODE_FROM") = mParam("RENTER_CODE_TO") Then
            strprint = strprint & ", ผู้เช่า: " & mParam("RENTER_CODE_FROM") & " " & mParam("RENTER_NAME_FROM")
         Else
            strprint = strprint & ", ผู้เช่า: " & mParam("RENTER_CODE_FROM") & " - " & mParam("RENTER_CODE_TO")
         End If
      End If
      
      If mParam("RENT_YYYY_MM_FR") <> "" Then
         If mParam("RENT_YYYY_MM_FR") = mParam("RENT_YYYY_MM_TO") Then
            strprint = strprint & ", ค่าเช่าประจำเดือน / ปี: " & mParam("RENT_YY_MM_NAME_FR")
         Else
            strprint = strprint & ", ค่าเช่าประจำเดือน / ปี: " & mParam("RENT_YY_MM_NAME_FR") & " - " & mParam("RENT_YY_MM_NAME_TO")
         End If
      End If
      
      If mParam("DATE_FROM") <> gConstMskDate Then
         strprint = strprint & ", ตั้งแต่วันที่: " & mParam("DATE_FROM") & " ถึง " & mParam("DATE_TO")
      End If
      
      strprint = strprint & "|"
      
      Call .AddTable("100|;", "", strprint, pcol())
      
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
      mvsp.CancelPrintFile = False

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
   Dim dblCurY As Double

   Dim sExpCol As String

   If Not mblnPrintHeader Then Exit Sub
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER - 2
   mvsp.FontBold = False
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   
   sExpCol = "รหัสศูนย์ฯ|รหัสศูนย์ฯ|"
   
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 16)
   dblCurY = mvsp.currentY
   strprint = "ลำดับ|วันที่ได้รับ|เลขที่ใบแจ้งหนี้|วันที่แจ้งหนี้|จำนวนเงิน|ระยะเวลา|เลขที่หนังสือ|ลงวันที่|" & _
      "วันที่ครบ|จำนวนวัน|วันที่ชำระเงิน|ระยะเวลา|ชำระเกิน|วันที่|จำนวนเงิน|ระยะเวลา"
   Call mvsp.AddExportCol(sExpCol)
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
   
   strprint = "ที่|รายงาน|ค่าเช่า|ค่าเช่า|ที่แจ้งหนี้|ที่ใช้ในการ|||" & _
      "กำหนดชำระ|ที่ครบ||ที่ใช้ใน|กำหนด|นำส่งเงิน|ที่นำส่ง|ที่ใช้ในการ"
   sExpCol = "ผู้ให้เช่า|ผู้เช่า|"
   Call mvsp.AddExportCol(sExpCol)
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
   
   strprint = "|ค่าเช่าจาก||||แจ้งหนี้|||" & _
      "|กำหนดชำระ||การชำระ|นับจากวันที่|||นำส่งเงิน"
   sExpCol = "||"
   Call mvsp.AddExportCol(sExpCol)
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
   
   strprint = "|ส่วน||||นับจากวันที่||||นับจากวันที่||นับจากวันที่|หนังสือ (วัน)|||นับจากวันที่"
   Call mvsp.AddExportCol(sExpCol)
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
   
   strprint = "|สารสนเทศ||||ได้รับรายงาน||||หนังสือ (วัน)||หนังสือ (วัน)||||หนังสือ (วัน)"
   Call mvsp.AddExportCol(sExpCol)
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
   
   strprint = "|||||ค่าเช่า (วัน)||||||||||"
   Call mvsp.AddExportCol(sExpCol)
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
   
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 16)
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
   Dim pdata(0 To COL.C_COUNT) As String
   Dim i As Long
   Dim strprint As String
   Dim pcol() As Long
   Dim cls As clsPipeData

   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_FR", mParam("RENT_ORG_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_TO", mParam("RENT_ORG_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_FR", mParam("RENTER_CODE_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_TO", mParam("RENTER_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", mParam("RENTER_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YYYY_MM_FR", mParam("RENT_YYYY_MM_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YYYY_MM_TO", mParam("RENT_YYYY_MM_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK", mParam("ORG_TASK")) Then GoTo BEFORE_EXIT
  
   If mParam("DATE_FROM") <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "SEND_DATE_FR", DateDMY2YMD(mParam("DATE_FROM"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "SEND_DATE_TO", DateDMY2YMD(mParam("DATE_TO"))) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "A2_RepACCR204", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.C_RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(COL.C_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL.C_SEND_DATE, "SEND_DATE")
   Call cls.SetValue(COL.C_INV_DOC_NO, "INV_DOC_NO")
   Call cls.SetValue(COL.C_INV_DOC_DATE, "INV_DOC_DATE")
   Call cls.SetValue(COL.C_INV_AMT, "INV_AMT")
   Call cls.SetValue(COL.C_DIF_INV_DAY, "DIF_INV_DAY")
   Call cls.SetValue(COL.C_SK_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_SK_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_DUE_DATE, "DUE_DATE")
   Call cls.SetValue(COL.C_DIF_DUE_DAY, "DIF_DUE_DAY")
   Call cls.SetValue(COL.C_PAY_DATE, "PAY_DATE")
   Call cls.SetValue(COL.C_DIF_PAY_DAY, "DIF_PAY_DAY")
   Call cls.SetValue(COL.C_OVERDUE_DAY, "OVERDUE_DAY")
   Call cls.SetValue(COL.C_SEND_TREASURY_DATE, "SEND_TREASURY_DATE")
   Call cls.SetValue(COL.C_SEND_AMT, "SEND_AMT")
   Call cls.SetValue(COL.C_DIF_SEND_TR_DAY, "DIF_SEND_TR_DAY")
   
   sRentOrgName = ""

   Call mArray.Init(COL.C_COUNT)
   For i = 0 To RowCount - 1
      pdata(COL.C_RENT_ORG_NAME) = cls.GetValue(COL.C_RENT_ORG_NAME)
      pdata(COL.C_RENTER_NAME) = Trim$(cls.GetValue(COL.C_RENTER_NAME))
      pdata(COL.C_SEND_DATE) = ThaiDate(cls.GetValue(COL.C_SEND_DATE))
      pdata(COL.C_INV_DOC_NO) = cls.GetValue(COL.C_INV_DOC_NO)
      pdata(COL.C_INV_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_INV_DOC_DATE))
      pdata(COL.C_INV_AMT) = Format_Money(cls.GetValue(COL.C_INV_AMT))
      pdata(COL.C_DIF_INV_DAY) = cls.GetValue(COL.C_DIF_INV_DAY)
      pdata(COL.C_SK_DOC_NO) = cls.GetValue(COL.C_SK_DOC_NO)
      pdata(COL.C_SK_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_SK_DOC_DATE))
      pdata(COL.C_DUE_DATE) = ThaiDate(cls.GetValue(COL.C_DUE_DATE))
      pdata(COL.C_DIF_DUE_DAY) = cls.GetValue(COL.C_DIF_DUE_DAY)
      pdata(COL.C_PAY_DATE) = ThaiDate(cls.GetValue(COL.C_PAY_DATE))
      pdata(COL.C_DIF_PAY_DAY) = cls.GetValue(COL.C_DIF_PAY_DAY)
      pdata(COL.C_OVERDUE_DAY) = cls.GetValue(COL.C_OVERDUE_DAY)
      pdata(COL.C_SEND_TREASURY_DATE) = ThaiDate(cls.GetValue(COL.C_SEND_TREASURY_DATE))
      pdata(COL.C_SEND_AMT) = Format_Money(cls.GetValue(COL.C_SEND_AMT))
      pdata(COL.C_DIF_SEND_TR_DAY) = cls.GetValue(COL.C_DIF_SEND_TR_DAY)
      
      mArray.Add pdata
   Next i

   sRentOrgName = mArray(1, COL.C_RENT_ORG_NAME)
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub PrintSummaryRow(mvsp As SVSP, strarrTotal() As String, ByVal pExpCol As String)
   On Error GoTo ErrHandle

   Dim strDetail As String
   Dim strFormat As String

   With mvsp
      If strarrTotal(COL.C_REC_COUNT) <> "" Then
         strarrTotal(COL.C_DIF_INV_DAY) = val(strarrTotal(COL.C_DIF_INV_DAY)) / val(strarrTotal(COL.C_REC_COUNT))
         strarrTotal(COL.C_DIF_DUE_DAY) = val(strarrTotal(COL.C_DIF_DUE_DAY)) / val(strarrTotal(COL.C_REC_COUNT))
         strarrTotal(COL.C_DIF_PAY_DAY) = val(strarrTotal(COL.C_DIF_PAY_DAY)) / val(strarrTotal(COL.C_REC_COUNT))
         strarrTotal(COL.C_OVERDUE_DAY) = val(strarrTotal(COL.C_OVERDUE_DAY)) / val(strarrTotal(COL.C_REC_COUNT))
         strarrTotal(COL.C_DIF_SEND_TR_DAY) = val(strarrTotal(COL.C_DIF_SEND_TR_DAY)) / val(strarrTotal(COL.C_REC_COUNT))
      End If
      
      strDetail = "|||" & "รวม|" & Format_Money(strarrTotal(COL.C_INV_AMT)) & _
                           "|" & Format_Number(strarrTotal(COL.C_DIF_INV_DAY), 0) & _
                           "|||" & _
                           "|" & "" & _
                           "|" & _
                           "|" & Format_Number(strarrTotal(COL.C_DIF_PAY_DAY), 0) & _
                           "|" & Format_Number(strarrTotal(COL.C_OVERDUE_DAY), 0) & _
                           "|" & _
                           "|" & Format_Money(strarrTotal(COL.C_SEND_AMT)) & _
                           "|" & Format_Number(strarrTotal(COL.C_DIF_SEND_TR_DAY), 0) & _
                           "|"

      'DETAIL_FORMAT = "^4|^6|^8|^6|>6|^6|<10|^6|^6|^6|^6|^6|^6|^6|>6|^6;"
      'DETAIL_FORMAT = "^40|^60|^80|^75|>60|^60|<70|^60|^60|^60|^60|^60|^60|^60|>75|^ 60;"
      strFormat = "^0|^0|^0|>240|>75|^60|<70|^60|^60|^60|^60|^60|^60|^60|>75|^60;"

      Call CheckNewPage(mvsp, strFormat, strDetail, -1 * (.MarginTop))

      .StartTable

      Call .AddExportCol(pExpCol)
      Call .AddTable_MAdj(strFormat, strDetail, pcol, "")
      Call .TableCell(True, tcFontBold, 1, 1, 1, 16)
      Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 16)

      .EndTable

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSummaryRow")
   err.Raise gErrhandler.LastErrNo, "PrintSummaryRow", gErrhandler.LastErrMsg
End Sub



Private Sub PrintSummaryOrg(mvsp As SVSP, strarrOrgTotal() As String, ByVal pRentOrgName As String)
   On Error GoTo ErrHandle
   Dim strDetail As String
   Dim strFormat As String

   With mvsp
      If strarrOrgTotal(COL.C_REC_COUNT) <> "" Then
         strarrOrgTotal(COL.C_DIF_INV_DAY) = val(strarrOrgTotal(COL.C_DIF_INV_DAY)) / val(strarrOrgTotal(COL.C_REC_COUNT))
         strarrOrgTotal(COL.C_DIF_DUE_DAY) = val(strarrOrgTotal(COL.C_DIF_DUE_DAY)) / val(strarrOrgTotal(COL.C_REC_COUNT))
         strarrOrgTotal(COL.C_DIF_PAY_DAY) = val(strarrOrgTotal(COL.C_DIF_PAY_DAY)) / val(strarrOrgTotal(COL.C_REC_COUNT))
         strarrOrgTotal(COL.C_OVERDUE_DAY) = val(strarrOrgTotal(COL.C_OVERDUE_DAY)) / val(strarrOrgTotal(COL.C_REC_COUNT))
         strarrOrgTotal(COL.C_DIF_SEND_TR_DAY) = val(strarrOrgTotal(COL.C_DIF_SEND_TR_DAY)) / val(strarrOrgTotal(COL.C_REC_COUNT))
      End If
      
      strDetail = "|||" & pRentOrgName & "|" & Format_Money(strarrOrgTotal(COL.C_INV_AMT)) & _
                           "|" & Format_Number(strarrOrgTotal(COL.C_DIF_INV_DAY), 0) & _
                           "|||" & _
                           "|" & "" & _
                           "|" & _
                           "|" & Format_Number(strarrOrgTotal(COL.C_DIF_PAY_DAY), 0) & _
                           "|" & Format_Number(strarrOrgTotal(COL.C_OVERDUE_DAY), 0) & _
                           "|" & _
                           "|" & Format_Money(strarrOrgTotal(COL.C_SEND_AMT)) & _
                           "|" & Format_Number(strarrOrgTotal(COL.C_DIF_SEND_TR_DAY), 0) & _
                           "|"

      strFormat = "^0|^0|^0|>240|>75|^60|<70|^60|^60|^60|^60|^60|^60|^60|>75|^60;"

      Call CheckNewPage(mvsp, strFormat, strDetail, -1 * (.MarginTop))

      .StartTable

      Call .AddExportCol("||")
      Call .AddTable_MAdj(strFormat, strDetail, pcol, "")
      Call .TableCell(True, tcFontBold, 1, 1, 1, 16)
      Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 16)

      .EndTable

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSummaryOrg")
   err.Raise gErrhandler.LastErrNo, "PrintSummaryOrg", gErrhandler.LastErrMsg
End Sub

Private Sub PrintSummaryAllOrg(mvsp As SVSP, strarrAllOrgTotal() As String)
   On Error GoTo ErrHandle
   Dim strDetail As String
   Dim strFormat As String

   With mvsp
      If strarrAllOrgTotal(COL.C_REC_COUNT) <> "" Then
         strarrAllOrgTotal(COL.C_DIF_INV_DAY) = val(strarrAllOrgTotal(COL.C_DIF_INV_DAY)) / val(strarrAllOrgTotal(COL.C_REC_COUNT))
         strarrAllOrgTotal(COL.C_DIF_DUE_DAY) = val(strarrAllOrgTotal(COL.C_DIF_DUE_DAY)) / val(strarrAllOrgTotal(COL.C_REC_COUNT))
         strarrAllOrgTotal(COL.C_DIF_PAY_DAY) = val(strarrAllOrgTotal(COL.C_DIF_PAY_DAY)) / val(strarrAllOrgTotal(COL.C_REC_COUNT))
         strarrAllOrgTotal(COL.C_OVERDUE_DAY) = val(strarrAllOrgTotal(COL.C_OVERDUE_DAY)) / val(strarrAllOrgTotal(COL.C_REC_COUNT))
         strarrAllOrgTotal(COL.C_DIF_SEND_TR_DAY) = val(strarrAllOrgTotal(COL.C_DIF_SEND_TR_DAY)) / val(strarrAllOrgTotal(COL.C_REC_COUNT))
      End If
      
      strDetail = "|||" & "รวมทั้งสิ้น" & "|" & Format_Money(strarrAllOrgTotal(COL.C_INV_AMT)) & _
                           "|" & Format_Number(strarrAllOrgTotal(COL.C_DIF_INV_DAY), 0) & _
                           "|||" & _
                           "|" & "" & _
                           "|" & _
                           "|" & Format_Number(strarrAllOrgTotal(COL.C_DIF_PAY_DAY), 0) & _
                           "|" & Format_Number(strarrAllOrgTotal(COL.C_OVERDUE_DAY), 0) & _
                           "|" & _
                           "|" & Format_Money(strarrAllOrgTotal(COL.C_SEND_AMT)) & _
                           "|" & Format_Number(strarrAllOrgTotal(COL.C_DIF_SEND_TR_DAY), 0) & _
                           "|"

      strFormat = "^0|^0|^0|>240|>75|^60|<70|^60|^60|^60|^60|^60|^60|^60|>75|^60;"

      Call CheckNewPage(mvsp, strFormat, strDetail, -1 * (.MarginTop))

      .StartTable

      Call .AddExportCol("||")
      Call .AddTable_MAdj(strFormat, strDetail, pcol, "")
      Call .TableCell(True, tcFontBold, 1, 1, 1, 16)
      Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 16)

      .EndTable

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSummaryAllOrg")
   err.Raise gErrhandler.LastErrNo, "PrintSummaryAllOrg", gErrhandler.LastErrMsg
End Sub

Private Function Operate(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim strFormat As String
   Dim strDetail As String
   Dim oldRenterName As String
   Dim oldRentOrgName As String
   Dim lngNO As Long
   Dim dblTextHieght As Double

   Dim strarrTotal() As String
   Dim strarrOrgTotal() As String
   Dim strarrAllOrgTotal() As String

   Dim sExpCol As String
   
   Dim bNewOrg As Boolean

   Operate = False
   With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = "^40|^60|^80|^60|>75|^60|<70|^60|^60|^60|^60|^60|^60|^60|>75|^ 60;"
      COLUMN_FORMAT = "^40|^60|^80|^60|^75|^60|^70|^60|^60|^60|^60|^60|^60|^60|^75|^!60;"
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
      .FontSize = G_FONTSIZEDETAIL - 2
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      lngNO = 0
      oldRenterName = ""
      oldRentOrgName = mArray(1, COL.C_RENT_ORG_NAME)
      sRentOrgName = mArray(1, COL.C_RENT_ORG_NAME)

      ReDim strarrTotal(0 To COL.C_COUNT) As String
      ReDim strarrOrgTotal(0 To COL.C_COUNT) As String
      ReDim strarrAllOrgTotal(0 To COL.C_COUNT) As String

      For i = 1 To mArray.ItemCount
         sExpCol = Join$(Array(mArray(i, COL.C_RENT_ORG_NAME), mArray(i, COL.C_RENTER_NAME)), "|")
         
         If oldRentOrgName <> mArray(i, COL.C_RENT_ORG_NAME) Then
            bNewOrg = True
         End If

         If oldRenterName <> mArray(i, COL.C_RENTER_NAME) Then
            If oldRenterName <> "" Then
               Call PrintSummaryRow(mvsp, strarrTotal, sExpCol)
            End If

            If bNewOrg Then
               Call PrintSummaryOrg(mvsp, strarrOrgTotal, sRentOrgName)

               ReDim strarrTotal(0 To COL.C_COUNT) As String
               ReDim strarrOrgTotal(0 To COL.C_COUNT) As String
               bNewOrg = False
               .NewPage
            End If

            strDetail = "ผู้เช่า " & mArray(i, COL.C_RENTER_NAME) & "|"
            dblTextHieght = 0
            Call CalTable(mvsp, pcol, "<100|;", strDetail, dblTextHieght)
            If (.currentY + dblTextHieght) > (.PageHeight - .MarginBottom) Then
               .NewPage
            End If

            .StartTable
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj("<100|;", strDetail, pcol, "")
            Call .TableCell(True, tcFontUnderline, 1, 1)
            .EndTable
            oldRenterName = mArray(i, COL.C_RENTER_NAME)
            lngNO = 0
            
            'Reset Value
            ReDim strarrTotal(0 To COL.C_COUNT) As String
         End If
         
         lngNO = lngNO + 1
         strDetail = lngNO & "|" & mArray(i, COL.C_SEND_DATE) & "|" & mArray(i, COL.C_INV_DOC_NO) & "|" & _
                             mArray(i, COL.C_INV_DOC_DATE) & "|" & mArray(i, COL.C_INV_AMT) & "|" & _
                             mArray(i, COL.C_DIF_INV_DAY) & "|" & mArray(i, COL.C_SK_DOC_NO) & "|" & _
                             mArray(i, COL.C_SK_DOC_DATE) & "|" & mArray(i, COL.C_DUE_DATE) & "|" & _
                             mArray(i, COL.C_DIF_DUE_DAY) & "|" & mArray(i, COL.C_PAY_DATE) & "|" & _
                             mArray(i, COL.C_DIF_PAY_DAY) & "|" & mArray(i, COL.C_OVERDUE_DAY) & "|" & _
                             mArray(i, COL.C_SEND_TREASURY_DATE) & "|" & mArray(i, COL.C_SEND_AMT) & _
                             "|" & mArray(i, COL.C_DIF_SEND_TR_DAY)

         'Grab value
         Dim tt As Long
         For tt = 0 To COL.C_COUNT - 1
            'If WhereIN(tt, 5, 6, 10, 12, 13, 15, 16) Then
               strarrTotal(tt) = CStr(val(strarrTotal(tt)) + val(Unformat_Money(mArray(i, tt))))
               strarrOrgTotal(tt) = CStr(val(strarrOrgTotal(tt)) + val(Unformat_Money(mArray(i, tt))))
               strarrAllOrgTotal(tt) = CStr(val(strarrAllOrgTotal(tt)) + val(Unformat_Money(mArray(i, tt))))
            'End If
         Next tt
         strarrTotal(COL.C_REC_COUNT) = val(strarrTotal(COL.C_REC_COUNT)) + 1
         strarrOrgTotal(COL.C_REC_COUNT) = val(strarrOrgTotal(COL.C_REC_COUNT)) + 1
         strarrAllOrgTotal(COL.C_REC_COUNT) = val(strarrAllOrgTotal(COL.C_REC_COUNT)) + 1

         Call .AddExportCol(sExpCol)
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")

         sRentOrgName = mArray(i, COL.C_RENT_ORG_NAME)
         oldRentOrgName = mArray(i, COL.C_RENT_ORG_NAME)
      Next i
      
      ' พิมพ์รายการสุดท้าย
      If mArray.ItemCount > 0 Then
         Call PrintSummaryRow(mvsp, strarrTotal, sExpCol)
         Call PrintSummaryOrg(mvsp, strarrOrgTotal, sRentOrgName)
         Call PrintSummaryAllOrg(mvsp, strarrAllOrgTotal)
      End If
                  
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
