VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR214"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME As String = "รายงานรายชื่อผู้ชำระเงินหลักประกันสู้ราคาขายทอดตลาด"
Private Const C_ORIENTATION = orPortrait

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT  As String
Private TOTAL_FORMAT  As String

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
Dim i As Long
Dim tmpOrgCode As String
Dim tmpOrgName As String
Dim tmpBailTypeName As String
Dim tmpBailDocNo As String
Dim tmpBailDocDate As String

Dim isLastPage As Boolean

Private Enum COL
   C_BAIL_TYPE_NAME
   C_ORG_FULLCODE
   C_ORG_NAME
   C_BAIL_DOC_NO
   C_BAIL_DOC_DATE
   C_DISPENSER_NAME
   C_RCP_DATE
   C_RCP_NO
   C_RCP_AMT
   C_REFUND_DATE
   C_DOH_NO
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
   Dim sCondition As String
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
      .TableBorder = tbNone
  
      If Not mblnNewPage Then Exit Sub
                  
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP
      
      sHeader1 = "รายชื่อผู้ชำระเงินหลักประกันสู้ราคาขายทอดตลาด"
      sHeader2 = Format_Org(tmpOrgCode) & "  " & tmpOrgName
      sHeader3 = ""
      Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<25|^50|>25;", fmtHeader2:="<25|^50|>25;")

      
'      HEAD_FORMAT = "<23|^54|>23;"
'      Call .AddTable(HEAD_FORMAT, "", "|รายชื่อผู้ชำระเงินหลักประกันสู้ราคาขายทอดตลาด|", pcol())
      
'      .StartTable
'         strPrint = "|" & Format_Org(tmpOrgCode) & "  " & tmpOrgName
'         strPrint = strPrint & "|วันที่พิมพ์: " & GetServerUserDate(True)
'
'         Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
'         Call .TableCell(False, tcFontBold, 1, 3)
'         Call .TableCell(G_FONTSIZEPAGEDATE - 1, tcFontSize, 1, 3)
'      .EndTable
      
      'Get Condition
      sCondition = "เงื่อนไข : ปีงบประมาณที่รับเงิน " & mParam("BUDGET_YEAR")
      sCondition = sCondition & ", ประเภท " & mParam("BAIL_TYPE_NAME")
      If mParam("BAIL_DOC_NO") <> "" Then
        sCondition = sCondition & ", ใบประกาศเลขที่ " & mParam("BAIL_DOC_NO")
      End If
      
      sCondition = sCondition & ", สถานะ " & mParam("STATUS_NAME")
      
      If mParam("RCP_DATE_FR") <> "" Then
        sCondition = sCondition & ", วันที่รับเงิน " & mParam("RCP_DATE_FR_TH")
        If mParam("RCP_DATE_FR") <> mParam("RCP_DATE_TO") Then
          sCondition = sCondition & " ถึง " & mParam("RCP_DATE_TO_TH")
        End If
      End If
      
      'Print Condition
      .FontSize = G_FONTSIZEDETAIL - 1
      .FontBold = False
      HEAD_FORMAT = "<0|<100|>0;"
      .FreeLine
      Call .AddTable(HEAD_FORMAT, "", "|" & sCondition & "|", pcol())
      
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
   If Not mblnPrintHeader Then Exit Sub
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
              
'   mvsp.FreeLine
   mvsp.TableBorder = tbAll
   mvsp.FontSize = G_FONTSIZEHEADER - 1
     
   strprint = "ลำดับที่|วันที่ประกาศฯ|เลขที่ประกาศฯ|ชื่อผู้ชำระ|วันที่รับเงิน|เลขที่ใบเสร็จรับเงิน|จำนวนเงิน|วันที่คืนเงิน"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol, "")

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
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", mParam("ORG_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", mParam("ORG_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_TYPE", mParam("BAIL_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_DOC_NO", mParam("BAIL_DOC_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", mParam("STATUS")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_FR", mParam("RCP_DATE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_TO", mParam("RCP_DATE_TO")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_RepACCR214", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

    'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Call mArray.Init(COL.C_COUNT)

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.C_BAIL_TYPE_NAME, "BAIL_TYPE_NAME")
   Call cls.SetValue(COL.C_ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_BAIL_DOC_NO, "BAIL_DOC_NO")
   Call cls.SetValue(COL.C_BAIL_DOC_DATE, "BAIL_DOC_DATE")
   Call cls.SetValue(COL.C_DISPENSER_NAME, "DISPENSER_NAME")
   Call cls.SetValue(COL.C_RCP_DATE, "RCP_DATE")
   Call cls.SetValue(COL.C_RCP_NO, "RCP_NO")
   Call cls.SetValue(COL.C_RCP_AMT, "RCP_AMT")
   Call cls.SetValue(COL.C_REFUND_DATE, "REFUND_DATE")
   Call cls.SetValue(COL.C_DOH_NO, "DOH_NO")
   
   For i = 1 To RowCount

      pdata(COL.C_BAIL_TYPE_NAME) = cls.GetValue(COL.C_BAIL_TYPE_NAME)
      pdata(COL.C_ORG_FULLCODE) = cls.GetValue(COL.C_ORG_FULLCODE)
      pdata(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pdata(COL.C_BAIL_DOC_NO) = cls.GetValue(COL.C_BAIL_DOC_NO)
      pdata(COL.C_BAIL_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_BAIL_DOC_DATE))
      pdata(COL.C_DISPENSER_NAME) = cls.GetValue(COL.C_DISPENSER_NAME)
      pdata(COL.C_RCP_DATE) = ThaiDate(cls.GetValue(COL.C_RCP_DATE))
      pdata(COL.C_RCP_NO) = cls.GetValue(COL.C_RCP_NO)
      pdata(COL.C_RCP_AMT) = Format_Money(cls.GetValue(COL.C_RCP_AMT))
      pdata(COL.C_REFUND_DATE) = ThaiDate(cls.GetValue(COL.C_REFUND_DATE))
      pdata(COL.C_DOH_NO) = cls.GetValue(COL.C_DOH_NO)
      mArray.Add pdata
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

Dim Row As Long
Dim lngDetailCount As Long
Dim dblTextHieght As Double
Dim bEndPage As Boolean
Dim oldOrgCode As String
Dim oldOrgName As String
Dim oldBailDocNo As String
Dim totDocNo As Double
Dim totOrg As Double
Dim sDohNo As String

Dim strDetail As String

   Operate = False
      With mvsp
      HEAD_FORMAT = "<0|^100|>0;"
      DETAIL_FORMAT = "^6|^10|<19|<19|^10|^13|>13|^10;"
      COLUMN_FORMAT = "^6|^10|^19|^19|^10|^13|^13|^10;"
      TOTAL_FORMAT = "^0|^0|^0|^0|^0|>77|>13|^10;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      
      Call GetData(errcode)
      
      ' Set First Record
        tmpBailTypeName = mArray(1, COL.C_BAIL_TYPE_NAME)
        tmpOrgCode = mArray(1, COL.C_ORG_FULLCODE)
        tmpOrgName = mArray(1, COL.C_ORG_NAME)
        tmpBailDocNo = mArray(1, COL.C_BAIL_DOC_NO)
        tmpBailDocDate = mArray(1, COL.C_BAIL_DOC_DATE)
        
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 1
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      oldOrgCode = tmpOrgCode
      oldOrgName = tmpOrgName
      oldBailDocNo = tmpBailDocNo
      totDocNo = 0
      totOrg = 0
      Row = 1
      For i = 1 To mArray.ItemCount
         'Set Header Data
         tmpBailTypeName = mArray(i, COL.C_BAIL_TYPE_NAME)
         tmpOrgCode = mArray(i, COL.C_ORG_FULLCODE)
         tmpOrgName = mArray(i, COL.C_ORG_NAME)
         tmpBailDocNo = mArray(i, COL.C_BAIL_DOC_NO)
         tmpBailDocDate = mArray(i, COL.C_BAIL_DOC_DATE)
         sDohNo = mArray(i, COL.C_DOH_NO)
         
         If oldOrgCode <> tmpOrgCode Then
              .FontBold = True
              'Print Total Record - Bail Doc No
              strDetail = "|||||รวม ประกาศฯ เลขที่ " & oldBailDocNo & "|" & Format_Money(str(totDocNo)) & "|"
              .StartTable
                  Call .AddTable_MAdj(TOTAL_FORMAT, strDetail, pcol, "0|0|0|0|0|0|0.9|0")
                  Call .TableCell(True, tcFontBold, 1, 1, 1, 8)
                  Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 8)
               .EndTable
               
              'Print Total Record - Org
              strDetail = "|||||รวม " & oldOrgCode & " : " & oldOrgName & "|" & Format_Money(str(totOrg)) & "|"
              .StartTable
                  Call .AddTable_MAdj(TOTAL_FORMAT, strDetail, pcol, "0|0|0|0|0|0|0.9|0")
                  Call .TableCell(True, tcFontBold, 1, 1, 1, 8)
                  Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 8)
               .EndTable
               
              'Set New Data
              totDocNo = val(Unformat_Money(mArray(i, COL.C_RCP_AMT)))
              totOrg = val(Unformat_Money(mArray(i, COL.C_RCP_AMT)))
              Row = 1
              .NewPage
              
         ElseIf oldBailDocNo <> tmpBailDocNo Then
              .FontBold = True
              'Print Total Record - Bail Doc No
              strDetail = "|||||รวม ประกาศฯ เลขที่ " & oldBailDocNo & "|" & Format_Money(str(totDocNo)) & "|"
              .StartTable
                  Call .AddTable_MAdj(TOTAL_FORMAT, strDetail, pcol, "0|0|0|0|0|0|0.9|0")
                  Call .TableCell(True, tcFontBold, 1, 1, 1, 8)
                  Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 8)
               .EndTable
              
              'Set New Data
              totDocNo = val(Unformat_Money(mArray(i, COL.C_RCP_AMT)))
              totOrg = totOrg + val(Unformat_Money(mArray(i, COL.C_RCP_AMT)))
              
         Else
              totDocNo = totDocNo + val(Unformat_Money(mArray(i, COL.C_RCP_AMT)))
              totOrg = totOrg + val(Unformat_Money(mArray(i, COL.C_RCP_AMT)))
              
         End If
         
         .FontBold = False
         
         If sDohNo <> "" Then
                strDetail = Row & "|" & mArray(i, COL.C_BAIL_DOC_DATE) & "|" & mArray(i, COL.C_BAIL_DOC_NO) & vbCrLf & "(" & Format_Machine(sDohNo) & ")" & _
                           "|" & mArray(i, COL.C_DISPENSER_NAME) & "|" & mArray(i, COL.C_RCP_DATE) & "|" & _
                           mArray(i, COL.C_RCP_NO) & "|" & mArray(i, COL.C_RCP_AMT) & "|" & mArray(i, COL.C_REFUND_DATE)
         Else
                strDetail = Row & "|" & mArray(i, COL.C_BAIL_DOC_DATE) & "|" & mArray(i, COL.C_BAIL_DOC_NO) & "|" & _
                                    mArray(i, COL.C_DISPENSER_NAME) & "|" & mArray(i, COL.C_RCP_DATE) & "|" & _
                                    mArray(i, COL.C_RCP_NO) & "|" & mArray(i, COL.C_RCP_AMT) & "|" & mArray(i, COL.C_REFUND_DATE)
          End If
         
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0|0|0.9|0.9|0|0|0|0")
     
          Row = Row + 1
         oldOrgCode = tmpOrgCode
         oldOrgName = tmpOrgName
         oldBailDocNo = tmpBailDocNo
      Next i
      
      .FontBold = True
      'Print Total Record - Bail Doc No
        strDetail = "|||||รวม ประกาศฯ เลขที่ " & oldBailDocNo & "|" & Format_Money(str(totDocNo)) & "|"
        .StartTable
           Call .AddTable_MAdj(TOTAL_FORMAT, strDetail, pcol, "0|0|0|0|0|0|0.9|0")
           Call .TableCell(True, tcFontBold, 1, 1, 1, 8)
           Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 8)
        .EndTable
        
        'Print Total Record - Org
        strDetail = "|||||รวม " & oldOrgCode & " : " & oldOrgName & "|" & Format_Money(str(totOrg)) & "|"
        .StartTable
            Call .AddTable_MAdj(TOTAL_FORMAT, strDetail, pcol, "0|0|0|0|0|0|0.9|0")
            Call .TableCell(True, tcFontBold, 1, 1, 1, 8)
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 8)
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


