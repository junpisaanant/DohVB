VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR522"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME = "เงินทุนหมุนเวียนค่าเครื่องจักรกล กรมทางหลวง"
Private Const REPORT_NAME = "รายงานรายละเอียดลูกหนี้ค่าเช่ารายตัว"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2 As String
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
Private isLastPage As Boolean
Dim strprint As String
Dim pcol() As Long

Private Enum COL
    C_ORG_ID_PARENT
    C_ORG_CODE
    C_ORG_NAME
    C_INV_AMT
    C_RECEIVE_AMT
    C_DIF_AMT
    C_TOT_INV_AMT
    C_TOT_RECEIVE_AMT
    C_TOT_DIF_AMT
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
   
   mvsp.CancelPrintFile = mvsp.SaveFile And Not isLastPage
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
   
   With mvsp

      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
'      If mvsp.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
'         If mvsp.SaveFile Then
'            If Not mvsp.CancelPrintFile Then mvsp.CancelPrintFile = True
'         End If
'      End If
      ' ======= Default Report Head  ================

      .TableBorder = tbNone

      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP

      
      sHeader1 = TITLE_NAME
      sHeader2 = REPORT_NAME & "  ประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
      sHeader3 = ""
      Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<25|^50|>25;", fmtHeader2:="<25|^50|>25;", fmtHeader3:="<25|^50|>25;")

      
'      HEAD_FORMAT = "<20|^60|>20;"
'      .FreeLine
'
'      Call .AddTable(HEAD_FORMAT, "", "|" & TITLE_NAME & "|", pcol())
'
'      strprint = "|" & REPORT_NAME & "  ประจำปีงบประมาณ " & mParam("BUDGET_YEAR") & " |"
'      Call .AddTable(HEAD_FORMAT, "", strprint, pcol())

      

      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      Call .FreeLine
      
      strprint = "หมายเหตุ: *แจ้งหนี้  แสดงข้อมูลตามวันที่บันทึก สก.,   **รับเงิน  แสดงข้อมูลตามวันที่เงินเข้าคลัง (วันที่บันทึกรับเงินรายได้)|"
      Call .AddTable("100|;", "", strprint, pcol())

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
    Dim dblTmpCurY As Double
    Dim pYearMonth As String

    If Not mblnPrintHeader Then Exit Sub
    
    pYearMonth = mParam("YM_FR_NAME")
     

'      HEAD_FORMAT = "<10|^80|>10;"
'      COLUMN_FORMAT = "^5|^5|^18|^36|^!36;"
'      COLUMN_FORMAT2 = "^5|^5|^18|^12|^12|^12|^12|^12|^!12;"

   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = 12
   mvsp.FontBold = True
     
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 5)
   dblTmpCurY = mvsp.currentY
   strprint = "ลำดับ|รหัส|หน่วยงาน|" & pYearMonth & "|รวมทั้งปีงบประมาณ " & mParam("BUDGET_YEAR")
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 4, 5)
   strprint = "|||*แจ้งหนี้|**รับเงิน|ผลต่าง|รวมแจ้งหนี้|รวมรับเงิน|รวมผลต่าง"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strprint, pcol, "")
   strprint = "|||||||กระทรวงการคลัง|(-เกิน/+ขาด)"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strprint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT2, 1, 9)
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT2, 1, dblTmpCurY, mvsp.currentY)
   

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
   If Not SASDAddVar(gSaSc, pSASD, "YEAR_MONTH", mParam("YEAR_MONTH_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", mParam("ORG_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", mParam("ORG_CODE_TO")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A5_RepACCR522", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(gSaSc.SASDGetValue(rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL.C_ORG_ID_PARENT, "ORG_ID_PARENT")
   Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_INV_AMT, "INV_AMT")
   Call cls.SetValue(COL.C_RECEIVE_AMT, "RECEIVE_AMT")
   Call cls.SetValue(COL.C_DIF_AMT, "DIF_AMT")
   Call cls.SetValue(COL.C_TOT_INV_AMT, "TOT_INV_AMT")
   Call cls.SetValue(COL.C_TOT_RECEIVE_AMT, "TOT_RECEIVE_AMT")
   Call cls.SetValue(COL.C_TOT_DIF_AMT, "TOT_DIF_AMT")
 
   Call mArray.Init(COL.C_COUNT)
   For i = 0 To Rowcount - 1
      pdata(COL.C_ORG_ID_PARENT) = cls.GetValue(COL.C_ORG_ID_PARENT)
      pdata(COL.C_ORG_CODE) = cls.GetValue(COL.C_ORG_CODE)
      pdata(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pdata(COL.C_INV_AMT) = Format_Money(cls.GetValue(COL.C_INV_AMT))
      pdata(COL.C_RECEIVE_AMT) = Format_Money(cls.GetValue(COL.C_RECEIVE_AMT))
      pdata(COL.C_DIF_AMT) = Format_Money(cls.GetValue(COL.C_DIF_AMT))
      pdata(COL.C_TOT_INV_AMT) = Format_Money(cls.GetValue(COL.C_TOT_INV_AMT))
      pdata(COL.C_TOT_RECEIVE_AMT) = Format_Money(cls.GetValue(COL.C_TOT_RECEIVE_AMT))
      pdata(COL.C_TOT_DIF_AMT) = Format_Money(cls.GetValue(COL.C_TOT_DIF_AMT))
      mArray.Add pdata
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
Dim dblTextHieght As Double
Dim strDetail As String
Dim sumInvAmt As Double
Dim sumReceiveAmt As Double
Dim sumDifAmt As Double
Dim sumTotInvAmt As Double
Dim sumTotReceiveAmt As Double
Dim sumTotDifAmt As Double
Dim totInvAmt As Double
Dim totReceiveAmt As Double
Dim totDifAmt As Double
Dim totTotInvAmt As Double
Dim totTotReceiveAmt As Double
Dim totTotDifAmt As Double
Dim oldOrgRentId As String

   Operate = False
      With mvsp
          HEAD_FORMAT = "<10|^80|>10;"
          COLUMN_FORMAT = "^5|^5|^18|^36|^!36;"
          COLUMN_FORMAT2 = "^5|^5|^18|^12|^12|^12|^12|^12|^!12;"
          DETAIL_FORMAT = "^5|^5|<18|>12|>12|>12|>12|>12|>!12;"
          TOTAL_FORMAT = "^0|^28|^0|>12|>12|>12|>12|>12|>!12;"
                                                  
          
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
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If

        If mArray.ItemCount > 0 Then oldOrgRentId = mArray(1, COL.C_ORG_ID_PARENT)
        
         For i = 1 To mArray.ItemCount
            If oldOrgRentId = mArray(i, COL.C_ORG_ID_PARENT) Then
                    strDetail = i & "|" & mArray(i, COL.C_ORG_CODE) & "|" & mArray(i, COL.C_ORG_NAME) & "|" & _
                                        mArray(i, COL.C_INV_AMT) & "|" & mArray(i, COL.C_RECEIVE_AMT) & "|" & mArray(i, COL.C_DIF_AMT) & "|" & _
                                        mArray(i, COL.C_TOT_INV_AMT) & "|" & mArray(i, COL.C_TOT_RECEIVE_AMT) & "|" & mArray(i, COL.C_TOT_DIF_AMT)
                    Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "||0.95||||||")
                    sumInvAmt = sumInvAmt + CDbl(Unformat_Money(mArray(i, COL.C_INV_AMT)))
                    sumReceiveAmt = sumReceiveAmt + CDbl(Unformat_Money(mArray(i, COL.C_RECEIVE_AMT)))
                    sumDifAmt = sumDifAmt + CDbl(Unformat_Money(mArray(i, COL.C_DIF_AMT)))
                    sumTotInvAmt = sumTotInvAmt + CDbl(Unformat_Money(mArray(i, COL.C_TOT_INV_AMT)))
                    sumTotReceiveAmt = sumTotReceiveAmt + CDbl(Unformat_Money(mArray(i, COL.C_TOT_RECEIVE_AMT)))
                    sumTotDifAmt = sumTotDifAmt + CDbl(Unformat_Money(mArray(i, COL.C_TOT_DIF_AMT)))
                    oldOrgRentId = mArray(i, COL.C_ORG_ID_PARENT)
            Else
'                   Ptint บรรทัดรวมของแต่ละศูนย์ต้นสังกัด
                    .FontBold = G_FONTBOLDTOP
                    
                    strDetail = "|รวม||" & Format_Money(str(sumInvAmt)) & "|" & Format_Money(str(sumReceiveAmt)) & "|" & _
                                        Format_Money(str(sumDifAmt)) & "|" & Format_Money(str(sumTotInvAmt)) & "|" & _
                                        Format_Money(str(sumTotReceiveAmt)) & "|" & Format_Money(str(sumTotDifAmt))
                    Call .AddTable_MAdj(TOTAL_FORMAT, strDetail, pcol, "||||||||")
                    totInvAmt = totInvAmt + sumInvAmt
                    totReceiveAmt = totReceiveAmt + sumReceiveAmt
                    totDifAmt = totDifAmt + sumDifAmt
                    totTotInvAmt = totTotInvAmt + sumTotInvAmt
                    totTotReceiveAmt = totTotReceiveAmt + sumTotReceiveAmt
                    totTotDifAmt = totTotDifAmt + sumTotDifAmt
                    sumInvAmt = 0
                    sumReceiveAmt = 0
                    sumDifAmt = 0
                    sumTotInvAmt = 0
                    sumTotReceiveAmt = 0
                    sumTotDifAmt = 0
                                        
                    .FontBold = G_FONTBOLDDETAIL
                    strDetail = i & "|" & mArray(i, COL.C_ORG_CODE) & "|" & mArray(i, COL.C_ORG_NAME) & "|" & _
                                        mArray(i, COL.C_INV_AMT) & "|" & mArray(i, COL.C_RECEIVE_AMT) & "|" & mArray(i, COL.C_DIF_AMT) & "|" & _
                                        mArray(i, COL.C_TOT_INV_AMT) & "|" & mArray(i, COL.C_TOT_RECEIVE_AMT) & "|" & mArray(i, COL.C_TOT_DIF_AMT)
                    Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "||0.95||||||")
                    sumInvAmt = sumInvAmt + CDbl(Unformat_Money(mArray(i, COL.C_INV_AMT)))
                    sumReceiveAmt = sumReceiveAmt + CDbl(Unformat_Money(mArray(i, COL.C_RECEIVE_AMT)))
                    sumDifAmt = sumDifAmt + CDbl(Unformat_Money(mArray(i, COL.C_DIF_AMT)))
                    sumTotInvAmt = sumTotInvAmt + CDbl(Unformat_Money(mArray(i, COL.C_TOT_INV_AMT)))
                    sumTotReceiveAmt = sumTotReceiveAmt + CDbl(Unformat_Money(mArray(i, COL.C_TOT_RECEIVE_AMT)))
                    sumTotDifAmt = sumTotDifAmt + CDbl(Unformat_Money(mArray(i, COL.C_TOT_DIF_AMT)))
                    oldOrgRentId = mArray(i, COL.C_ORG_ID_PARENT)
            End If
            
         Next i
         
        totInvAmt = totInvAmt + sumInvAmt
        totReceiveAmt = totReceiveAmt + sumReceiveAmt
        totDifAmt = totDifAmt + sumDifAmt
        totTotInvAmt = totTotInvAmt + sumTotInvAmt
        totTotReceiveAmt = totTotReceiveAmt + sumTotReceiveAmt
        totTotDifAmt = totTotDifAmt + sumTotDifAmt
         
        .FontBold = G_FONTBOLDTOP
        strDetail = "|รวม||" & Format_Money(str(sumInvAmt)) & "|" & Format_Money(str(sumReceiveAmt)) & "|" & _
                            Format_Money(str(sumDifAmt)) & "|" & Format_Money(str(sumTotInvAmt)) & "|" & _
                            Format_Money(str(sumTotReceiveAmt)) & "|" & Format_Money(str(sumTotDifAmt))
        Call .AddTable_MAdj(TOTAL_FORMAT, strDetail, pcol, "||||||||")
                    
        strDetail = "|รวมทั้งสิ้น||" & Format_Money(str(totInvAmt)) & "|" & Format_Money(str(totReceiveAmt)) & "|" & _
                            Format_Money(str(totDifAmt)) & "|" & Format_Money(str(totTotInvAmt)) & "|" & _
                            Format_Money(str(totTotReceiveAmt)) & "|" & Format_Money(str(totTotDifAmt))
        Call .AddTable_MAdj(TOTAL_FORMAT, strDetail, pcol, "||||||||")
        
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






