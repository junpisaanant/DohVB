VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR223"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME = "รายงานการขอถอนคืนเงินรายได้"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String
Private DETAIL_FORMAT_AMT As String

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
Private oldRcoNo As String
Dim strPrint As String
Dim pcol() As Long
Dim OldEQTypeCode As String
Dim OldRentCode As String

Dim isLastPage As Boolean

Private Enum COL
    C_ORG_CODE
    C_ORG_NAME
    C_REVENUE_TYPE
    C_WD_DOC_NO
    C_DOC_NO
    C_DOC_DATE
    C_WD_AMT
    C_REPATRIATE_TYPE
    C_RECEIVE_GF15
    C_RECEIVE_DATE
    C_SEND_AMT
    C_DOC_STATUS
    C_STATUS
    C_REC_BG_YEAR
    C_BUDGET_YEAR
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

Private Function clsReport_ExcelPrint(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errCode As Long) As Boolean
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

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   If Not Operate(errCode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errCode)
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

      HEAD_FORMAT = "<22|^54|>24;"
      
      Call .AddTable(HEAD_FORMAT, "", "|เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|", pcol())
      
      .StartTable
         
         strPrint = "|รายงานการขอถอนคืนเงินรายได้ ประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
         
         strPrint = strPrint & "|วันที่พิมพ์: " & GetServerUserDate(True)
         
         Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
   
      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      'strPrint = "เงื่อนไข: ปีงบประมาณที่ขอถอนคืน " & mParam("BUDGET_YEAR")
      strPrint = "เงื่อนไข: ประเภทปีงบประมาณ "
      Select Case mParam("BG_YEAR_TYPE")
         Case "W": strPrint = strPrint & "ปีงบประมาณที่ขอถอนคืน"
         Case "R": strPrint = strPrint & "ปีงบประมาณต้นเรื่อง"
      End Select
      
      If mParam("REC_BG_YEAR") <> "" Then
            strPrint = strPrint & " , ปีงบประมาณที่ได้รับเงินคืน " & mParam("REC_BG_YEAR")
      End If
      
      If mParam("ORG_CODE_FROM") <> gConstOrgFormat Then
         If mParam("ORG_CODE_FROM") <> mParam("ORG_CODE_TO") Then
            strPrint = strPrint & " , หน่วยงาน " & mParam("ORG_CODE_FROM") & " ถึง " & mParam("ORG_CODE_TO")
         Else
            strPrint = strPrint & " , หน่วยงาน " & mParam("ORG_CODE_FROM") & "  " & mParam("ORG_NAME_FROM")
         End If
      End If
    
      strPrint = strPrint & " , ประเภทการนำส่งคืน " & mParam("REPATRIATE_TYPE_NAME")
      strPrint = strPrint & " , สถานะเอกสาร " & mParam("DOC_STATUS_NAME")
      strPrint = strPrint & " , ประเภทรายรับ " & mParam("REVENUE_TYPE_NAME")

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
Dim dblTmpCurY As Double
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER - 2
   mvsp.FontBold = False
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   
   strPrint = "|รหัส|หน่วยงาน|ประเภทรายรับ|เอกสารถอนคืน" & vbCrLf & "เลขที่|เลขที่หนังสือ|วันที่หนังสือ|จำนวนเงิน" & vbCrLf & "ที่ถอนคืน|ประเภท" & vbCrLf & "การนำส่งคืน|เลขที่ GF15/GF16 (ส่วนกลาง)|วันที่เงินเข้า" & vbCrLf & "ในระบบ GFMIS|จำนวนเงินเข้า" & vbCrLf & "ในระบบ GFMIS|สถานะ" & vbCrLf & "เอกสาร"
   
   Select Case mParam("BG_YEAR_TYPE")
      Case "W" 'ปีงบประมาณที่ขอถอนคืน
         strPrint = strPrint & "|ปีงบฯ" & vbCrLf & "ต้นเรื่อง"
      Case "R"     'ปีงบประมาณต้นเรื่อง
         strPrint = strPrint & "|ปีงบฯ" & vbCrLf & "ที่ขอ" & vbCrLf & "ถอนคืน"
   End Select
   strPrint = strPrint & "|ปีงบฯ" & vbCrLf & "ที่ได้รับ" & vbCrLf & "เงินคืน"
    
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol, "")
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim rowCount As Long
Dim pData(0 To COL.C_COUNT) As String
Dim i As Long
Dim strPrint As String
Dim pcol() As Long
Dim cls As clsPipeData

   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BG_YEAR_TYPE", mParam("BG_YEAR_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_BG_YEAR", mParam("REC_BG_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mParam("REVENUE_TYPE_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPATRIATE_TYPE", mParam("REPATRIATE_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_STATUS", mParam("DOC_STATUS")) Then GoTo BEFORE_EXIT
   
   If mParam("ORG_CODE_FROM") <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", Unformat_Org(mParam("ORG_CODE_FROM"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(mParam("ORG_CODE_TO"))) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "A2_RepACCR220", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_REVENUE_TYPE, "REVENUE_TYPE")
   Call cls.SetValue(COL.C_WD_DOC_NO, "WD_DOC_NO")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_WD_AMT, "WD_AMT")
   Call cls.SetValue(COL.C_REPATRIATE_TYPE, "REPATRIATE_TYPE")
   Call cls.SetValue(COL.C_RECEIVE_GF15, "RECEIVE_GF15")
   Call cls.SetValue(COL.C_RECEIVE_DATE, "RECEIVE_DATE")
   Call cls.SetValue(COL.C_SEND_AMT, "SEND_AMT")
   Call cls.SetValue(COL.C_DOC_STATUS, "DOC_STATUS")
   Call cls.SetValue(COL.C_STATUS, "STATUS")
   Call cls.SetValue(COL.C_REC_BG_YEAR, "REC_BG_YEAR")
   Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
   
   Call mArray.Init(COL.C_COUNT)
   For i = 0 To rowCount - 1
      pData(COL.C_ORG_CODE) = cls.GetValue(COL.C_ORG_CODE)
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pData(COL.C_REVENUE_TYPE) = cls.GetValue(COL.C_REVENUE_TYPE)
      pData(COL.C_WD_DOC_NO) = cls.GetValue(COL.C_WD_DOC_NO)
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_WD_AMT) = Format_Money(cls.GetValue(COL.C_WD_AMT))
      pData(COL.C_REPATRIATE_TYPE) = cls.GetValue(COL.C_REPATRIATE_TYPE)
      pData(COL.C_RECEIVE_GF15) = cls.GetValue(COL.C_RECEIVE_GF15)
      pData(COL.C_RECEIVE_DATE) = cls.GetValue(COL.C_RECEIVE_DATE)
      pData(COL.C_SEND_AMT) = Format_Money(cls.GetValue(COL.C_SEND_AMT))
      pData(COL.C_DOC_STATUS) = cls.GetValue(COL.C_DOC_STATUS)
      pData(COL.C_STATUS) = cls.GetValue(COL.C_STATUS)
      pData(COL.C_REC_BG_YEAR) = cls.GetValue(COL.C_REC_BG_YEAR)
      pData(COL.C_BUDGET_YEAR) = cls.GetValue(COL.C_BUDGET_YEAR)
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

Private Function Operate(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strDetail As String
Dim dblAmt As String
Dim dblGFMISAmt As String
Dim dblTextHieght As Double
Dim dblTmpLine As Double
Dim dblTmpLine2 As Double
Dim sumWdStatus1 As Double
Dim sumWdStatus2 As Double
Dim sumWdStatus3 As Double
Dim sumWdTotal As Double
Dim sumSendStatus1 As Double
Dim sumSendStatus2 As Double
Dim sumSendStatus3 As Double
Dim sumSendTotal As Double

   Operate = False
      With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      'DETAIL_FORMAT = "^!0|^4|<11|<10|^9|<9|^7|>7|<9|^7|^7|>8|<7|^!5;"
      'DETAIL_FORMAT_AMT = "^!0|^0|^0|^0|^0|^0|>50|>7|^0|^0|>23|>8|<7|<!5;"
      'COLUMN_FORMAT = "^!0|^4|^11|^10|^9|^9|^7|^7|^9|^7|^7|^8|^7|^!5;"
      
      COLUMN_FORMAT = "^!0|^3|^11|^12|^9|^9|^6|^7|^8|^7|^7|^7|^6|^4|^!4;"
      DETAIL_FORMAT = "^!0|^3|<11|<12|^9|<9|^6|>7|<8|^7|^7|>7|<6|^4|^!4;"
      DETAIL_FORMAT_AMT = "^!0|^0|^0|^0|^0|^0|>50|>7|^0|^0|>22|>7|<6|<4|<!4;"

      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
'      If Not GetData(errcode) Then Exit Function
      Call GetData(errCode)
      
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 2
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If
      
      sumWdStatus1 = 0
      sumWdStatus2 = 0
      sumWdStatus3 = 0
      sumWdTotal = 0
      sumSendStatus1 = 0
      sumSendStatus2 = 0
      sumSendStatus3 = 0
      sumSendTotal = 0

         For i = 1 To mArray.ItemCount
                strDetail = "|" & mArray(i, COL.C_ORG_CODE) & "|" & mArray(i, COL.C_ORG_NAME) & "|" & mArray(i, COL.C_REVENUE_TYPE) & "|" & _
                             mArray(i, COL.C_WD_DOC_NO) & "|" & mArray(i, COL.C_DOC_NO) & "|" & mArray(i, COL.C_DOC_DATE) & "|" & _
                             mArray(i, COL.C_WD_AMT) & "|" & mArray(i, COL.C_REPATRIATE_TYPE) & "|" & mArray(i, COL.C_RECEIVE_GF15) & "|" & _
                             mArray(i, COL.C_RECEIVE_DATE) & "|" & mArray(i, COL.C_SEND_AMT) & "|" & mArray(i, COL.C_DOC_STATUS) & "|" & mArray(i, COL.C_BUDGET_YEAR) & "|" & mArray(i, COL.C_REC_BG_YEAR)
        
  
                  Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0|0|0.9|0|0.9|0|0|0|0.9|0|0|0|0|0|0")
           
                If mArray(i, COL.C_STATUS) = "1" Then
                    sumWdStatus1 = sumWdStatus1 + CDbl(Unformat_Money(mArray(i, COL.C_WD_AMT)))
                    sumSendStatus1 = sumSendStatus1 + CDbl(Unformat_Money(mArray(i, COL.C_SEND_AMT)))
                ElseIf mArray(i, COL.C_STATUS) = "2" Then
                    sumWdStatus2 = sumWdStatus2 + CDbl(Unformat_Money(mArray(i, COL.C_WD_AMT)))
                    sumSendStatus2 = sumSendStatus2 + CDbl(Unformat_Money(mArray(i, COL.C_SEND_AMT)))
                Else
                    sumWdStatus3 = sumWdStatus3 + CDbl(Unformat_Money(mArray(i, COL.C_WD_AMT)))
                    sumSendStatus3 = sumSendStatus3 + CDbl(Unformat_Money(mArray(i, COL.C_SEND_AMT)))
                End If
           
               sumWdTotal = sumWdTotal + CDbl(Unformat_Money(mArray(i, COL.C_WD_AMT)))
               sumSendTotal = sumSendTotal + CDbl(Unformat_Money(mArray(i, COL.C_SEND_AMT)))

            Next i
            
'            If sumWdStatus1 > 0 Then
'                 strDetail = "|รวมอยู่ระหว่างดำเนินการเบิกจ่าย|" & Format_Money(str(sumWdStatus1)) & "|รวมเงินเข้าในระบบ GFMIS |" & Format_Money(str(sumSendStatus1)) & "|"
'                 Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
'                 .StartTable
'                     Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
'                     Call .TableCell(True, tcFontBold, 1, 1, 1, 13)
'                     Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 13)
'                .EndTable
'            End If
'
'            If sumWdStatus2 > 0 Then
'                 strDetail = "|รวมจ่ายคืนหน่วยงาน/คลังแล้ว|" & Format_Money(str(sumWdStatus2)) & "|รวมเงินเข้าในระบบ GFMIS |" & Format_Money(str(sumSendStatus2)) & "|"
'                 Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
'                 .StartTable
'                     Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
'                     Call .TableCell(True, tcFontBold, 1, 1, 1, 13)
'                     Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 13)
'                .EndTable
'            End If
'
'            If sumWdStatus3 > 0 Then
'                 strDetail = "|รวมไม่อนุมัติให้ถอนคืน|" & Format_Money(str(sumWdStatus3)) & "|รวมเงินเข้าในระบบ GFMIS |" & Format_Money(str(sumSendStatus3)) & "|"
'                 Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
'                 .StartTable
'                     Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
'                     Call .TableCell(True, tcFontBold, 1, 1, 1, 13)
'                     Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 13)
'                .EndTable
'            End If

            strDetail = "||||||รวมทั้งสิ้น|" & Format_Money(str(sumWdTotal)) & "|||รวมเงินเข้าในระบบ GFMIS ทั้งสิ้น|" & Format_Money(str(sumSendTotal)) & "|||"
            Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
            .StartTable
                Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
                Call .TableCell(True, tcFontBold, 1, 1, 1, 21)
                Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 21)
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





