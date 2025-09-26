VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR537"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport

Private Const TITLE_NAME1 As String = "เงินทุนหมุนเวียนค่าเครื่องกลของกรมทางหลวง"
Private Const TITLE_NAME2 As String = "รายงานสรุปลูกหนี้คงค้างและเจ้าหนี้คงค้าง"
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
Private strprint As String
Private pcol() As Long
Private oldOrgCode As String
Private sOrgCode As String

Private isLastPage As Boolean

Private Enum COL
   C_ORG_CODE
   C_ORG_NAME
   C_DOC_DATE
   C_DOC_NO
   C_REQ_NO
   C_BIDDER_NAME
   C_DETAIL
   C_DEBTOR_AMT
   C_CREDITOR_AMT
   C_ORDER_NO
   C_REC_COUNT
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
      
   mvsp.CancelPrintFile = mvsp.SaveFile And Not isLastPage 'False => True
   Call PrintFooterGlobal(mvsp, SCREEN_ID)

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
   Dim sHeader1 As String
   Dim sHeader2 As String
   Dim sHeader3 As String
   Dim hasCondition As Boolean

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

      
      sHeader1 = TITLE_NAME1
      sHeader2 = TITLE_NAME2 & " " & "ประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
      sHeader3 = ""
      Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<25|^50|>25;", fmtHeader2:="<25|^50|>25;", fmtHeader3:="<25|^50|>25;")
     

      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      Call .FreeLine
      
      hasCondition = False
      strprint = "เงื่อนไข: "

      If mParam("ORG_CODE_FR") <> gConstOrgFormat Then
         If mParam("ORG_CODE_FR") = mParam("ORG_CODE_TO") Then
            strprint = strprint & "หน่วยงาน: " & mParam("ORG_CODE_FR") & " " & mParam("ORG_NAME_FR")
         Else
            strprint = strprint & "หน่วยงาน: " & mParam("ORG_CODE_FR") & " ถึง " & mParam("ORG_CODE_TO")
         End If
         hasCondition = True
      End If

      If mParam("DATA_GROUP_NAME") <> "" Then
          If hasCondition Then strprint = strprint & ", "
         strprint = strprint & "ประเภท: " & mParam("DATA_GROUP_NAME")
      End If

      If mParam("END_DATE") <> gConstMskDate Then
         If hasCondition Then strprint = strprint & ", "
         strprint = strprint & "สิ้นสุด ณ วันที่: " & mParam("END_DATE")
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
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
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
   mvsp.FontSize = G_FONTSIZEHEADER - 1
   mvsp.FontBold = False

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns

   sExpCol = "รหัสศูนย์ฯ|ชื่อศูนย์ฯ|"

   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 8)
   dblCurY = mvsp.currentY

   strprint = "ลำดับ|วันที่ใบสำคัญ|เลขที่ใบสำคัญ|เลขที่ฎีกา|ชื่อลูกหนี้ / เจ้าหนี้|รายละเอียด|จำนวนเงิน|จำนวนเงิน"
   Call mvsp.AddExportCol(sExpCol)
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")

   strprint = "||||||(หนี้ค้างรับ)|(หนี้ค้างจ่าย)"
   sExpCol = "||"
   Call mvsp.AddExportCol(sExpCol)
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")

   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 8)
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 1, dblCurY, mvsp.currentY)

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
   Dim pdata(0 To COL.C_COUNT) As String
   Dim i As Long
   Dim strprint As String
   Dim pcol() As Long
   Dim cls As clsPipeData

   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If mParam("END_DATE") <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "END_DATE", DateDMY2YMD(mParam("END_DATE"))) Then GoTo BEFORE_EXIT
   End If
   If mParam("ORG_CODE_FR") <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", Unformat_Org(mParam("ORG_CODE_FR"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(mParam("ORG_CODE_TO"))) Then GoTo BEFORE_EXIT
   End If
   If mParam("DATA_GROUP") <> "" And mParam("DATA_GROUP") <> 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "DATA_GROUP", mParam("DATA_GROUP")) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "A2_RepACCR222", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(gSaSc.SASDGetValue(rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_REQ_NO, "REQ_NO")
   Call cls.SetValue(COL.C_BIDDER_NAME, "BIDDER_NAME")
   Call cls.SetValue(COL.C_DETAIL, "DETAIL")
   Call cls.SetValue(COL.C_DEBTOR_AMT, "DEBTOR_AMT")
   Call cls.SetValue(COL.C_CREDITOR_AMT, "CREDITOR_AMT")
   Call cls.SetValue(COL.C_ORDER_NO, "ORDER_NO")

   sOrgCode = ""

   Call mArray.Init(COL.C_COUNT)
   For i = 0 To Rowcount - 1
      pdata(COL.C_ORG_CODE) = cls.GetValue(COL.C_ORG_CODE)
      pdata(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pdata(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pdata(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pdata(COL.C_REQ_NO) = cls.GetValue(COL.C_REQ_NO)
      pdata(COL.C_BIDDER_NAME) = cls.GetValue(COL.C_BIDDER_NAME)
      pdata(COL.C_DETAIL) = cls.GetValue(COL.C_DETAIL)
      pdata(COL.C_DEBTOR_AMT) = Format_Money(cls.GetValue(COL.C_DEBTOR_AMT))
      pdata(COL.C_CREDITOR_AMT) = Format_Money(cls.GetValue(COL.C_CREDITOR_AMT))
      pdata(COL.C_ORDER_NO) = cls.GetValue(COL.C_ORDER_NO)

      mArray.Add pdata
   Next i

   sOrgCode = mArray(1, COL.C_ORG_CODE)
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub PrintSummaryRow(mvsp As SVSP, ByVal pExpCol As String, ByVal pDetail As String)
   On Error GoTo ErrHandle

   Dim strFormat As String

   With mvsp
      strFormat = "^0|>0|>76|^0|<0|<0|>12|>!12;"
      
      Call CheckNewPage(mvsp, strFormat, pDetail, -1 * (.MarginTop))

      .StartTable

      Call .AddExportCol(pExpCol)
      Call .AddTable_MAdj(strFormat, pDetail, pcol, "")
      Call .TableCell(True, tcFontBold, 1, 1, 1, 8)
      Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 8)

      .EndTable

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSummaryRow")
   Err.Raise gErrhandler.LastErrNo, "PrintSummaryRow", gErrhandler.LastErrMsg
End Sub

Private Function Operate(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim strFormat As String
   Dim strDetail As String

   Dim lngNO As Long
   Dim dblTextHieght As Double
   Dim sExpCol As String
   
   Operate = False
   With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      COLUMN_FORMAT = "^5|^8|^13|^8|^15|^27|^12|^!12;"
      DETAIL_FORMAT = "^5|^8|<13|^8|<15|<27|>12|>!12;"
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

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 1
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll

      lngNO = 0
      oldOrgCode = ""
      sOrgCode = ""

      ReDim strarrTotal(0 To COL.C_COUNT) As String

      For i = 1 To mArray.ItemCount
         sOrgCode = mArray(i, COL.C_ORG_CODE)
         sExpCol = Join$(Array(Format_Org(mArray(i, COL.C_ORG_CODE)), mArray(i, COL.C_ORG_NAME)), "|")
         
         If mArray(i, COL.C_ORDER_NO) = "1" Then
            If oldOrgCode <> mArray(i, COL.C_ORG_CODE) Then
               sExpCol = "|"
               strDetail = mArray(i, COL.C_ORG_CODE) & ": " & mArray(i, COL.C_ORG_NAME) & "|"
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
   
               lngNO = 0
   
               'Reset Value
               ReDim strarrTotal(0 To COL.C_COUNT) As String
            End If

            sExpCol = Join$(Array(Format_Org(mArray(i, COL.C_ORG_CODE)), mArray(i, COL.C_ORG_NAME)), "|")
            
            lngNO = lngNO + 1
            strDetail = lngNO _
                              & "|" & mArray(i, COL.C_DOC_DATE) _
                              & "|" & mArray(i, COL.C_DOC_NO) _
                              & "|" & mArray(i, COL.C_REQ_NO) _
                              & "|" & mArray(i, COL.C_BIDDER_NAME) _
                              & "|" & mArray(i, COL.C_DETAIL) _
                              & "|" & mArray(i, COL.C_DEBTOR_AMT) _
                              & "|" & mArray(i, COL.C_CREDITOR_AMT)
   
            Call .AddExportCol(sExpCol)
            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0|0|0.9|0|0.9|0.9|0|0")

         ElseIf mArray(i, COL.C_ORDER_NO) = "2" Then
            sExpCol = "||"
            strDetail = "||รวม " & Format_Org(mArray(i, COL.C_ORG_CODE)) & "  : " & mArray(i, COL.C_ORG_NAME) _
                              & "||||" & mArray(i, COL.C_DEBTOR_AMT) _
                              & "|" & mArray(i, COL.C_CREDITOR_AMT)

            Call PrintSummaryRow(mvsp, sExpCol, strDetail)
         ElseIf mArray(i, COL.C_ORDER_NO) = "3" Then
            sExpCol = "||"
            strDetail = "||รวมทั้งสิ้น" _
                              & "||||" & mArray(i, COL.C_DEBTOR_AMT) _
                              & "|" & mArray(i, COL.C_CREDITOR_AMT)
         End If

         oldOrgCode = mArray(i, COL.C_ORG_CODE)
      Next i

      ' พิมพ์รายการสุดท้าย
      If mArray.ItemCount > 0 Then
         Call PrintSummaryRow(mvsp, sExpCol, strDetail)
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
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function




