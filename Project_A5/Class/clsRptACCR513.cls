VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR513"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME As String = "รายงานแบบ EF20 (รายงานยอดคงเหลือบัญชีแยกประเภททั่วไป)"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT     As String
Private COLUMN_FORMAT   As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT   As String
Private FOOTER_FORMAT   As String

Private mArray          As CgrdArray
Private mExcel          As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam          As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage     As Boolean
Private mblnBfooter     As Boolean
Private mFlagSortItem   As Boolean
Private SCREEN_ID       As String
Private MODULE_NAME     As String
Dim strprint            As String
Dim pcol()              As Long
Dim OldEQTypeCode       As String
Dim OldRentCode         As String
Dim totDrMmAmt          As Double
Dim totCrMmAmt          As Double
Dim totCfDrAmt          As Double
Dim totCfCrAmt          As Double

Dim CurrentSeqName As String

Private Enum col
   C_ACC_NAME
   C_ACC_CODE
   C_DR_MM_AMT
   C_CR_MM_AMT
   C_CF_DR_MM_AMT
   C_CF_CR_MM_AMT
   
   C_SEQ_NO
   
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

   '      Call PrintFooterGlobal(mvsp, SCREEN_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
   On Error GoTo ErrHandle
   Dim TextAlign     As TextAlignSettings
   Dim blnFItalic    As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold      As Boolean
   Dim intFSize      As Integer
   Dim tblBorder     As TableBorderSettings
   Dim strBudget     As String
   Dim strDate       As String
   Dim pcol()        As Long
   Dim strFormat     As String
   With mvsp

      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub

      ' ======= Default Report Head  ================

      .TableBorder = tbNone

      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP

      HEAD_FORMAT = "<25|^50|>!17|^!8;"
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!92|^!8|;", 2, 2)
      .StartTable
      Call .AddTable(HEAD_FORMAT, "", "|" & EF_HEADER & "||แบบ EF20", pcol())
      Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 4)
      .EndTable
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!92|^!8|;", 2, 2)
      
      
      strDate = "วันที่พิมพ์ : " & GetServerUserDate(True)
      .StartTable
        HEAD_FORMAT = "<25|^50|>25;"
        Call .AddTable(HEAD_FORMAT, "", "|รายงานยอดคงเหลือบัญชีแยกประเภททั่วไป|", pcol())
        Call .AddTable_MAdj(HEAD_FORMAT, "||" & strDate & ";", pcol(), "0|0|1.6|;")
        
        Call .TableCell(False, tcFontBold, 2, 3)
        Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 2, 3)
        Call .TableCell(taRightTop, tcAlign, 2, 3)
      .EndTable
      
      Call .FreeLine

      Call PrintHeader

      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
   On Error GoTo ErrHandle

   Dim pcol()     As Long
   Dim tbdTemp    As TableBorderSettings

   Dim sTableHead As String
   Dim dblTmpCurY As Double

   Dim i          As Long
   If Not mblnPrintHeader Then Exit Sub

   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbNone
   
   HEAD_FORMAT = ">7|<28|>8|^12|>5|^10|>8|^12|^10;"
   strprint = "ชื่อหน่วยงาน|" & mParam("ORG_NAME") & "|รหัสหน่วยงาน|" & Mid$(mParam("ORG_CODE"), 1, 3) & "|งวดที่|" & CurrentSeqName & "|ปีงบประมาณ|" & mParam("BUDGET_YEAR") & "|"
   Call mvsp.AddTable_MAdj(HEAD_FORMAT, strprint, pcol, "")
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 2)
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 4)
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 6)
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 8)
   
   mvsp.FreeLine
   
   mvsp.TableBorder = tbColumns
   
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 5)
   dblTmpCurY = mvsp.currentY
   strprint = "เลขที่บัญชี|รายการบัญชี|งวดนี้||ยอดสะสม"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 3, 5)
   strprint = "||เดบิต|เครดิต|เดบิต|เครดิต"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strprint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 5)
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 1, dblTmpCurY, mvsp.currentY)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD                   As Long
   Dim rcode                   As Long
   Dim sData                   As String
   Dim RowCount                As Long
   Dim pData(0 To col.C_COUNT) As String
   Dim i                       As Long
   Dim strprint                As String
   Dim pcol()                  As Long
   Dim cls                     As clsPipeData
   Dim DrMmAmt                 As String
   Dim CrMmAmt                 As String
   Dim CfDrAmt                 As String
   Dim CfCrAmt                 As String

   totDrMmAmt = 0
   totCrMmAmt = 0
   totCfDrAmt = 0
   totCfCrAmt = 0

   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEQ_NO_FR", mParam("SEQ_NO_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEQ_NO_TO", mParam("SEQ_NO_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_BG_FLAG", mParam("CLOSE_BG_FLAG")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_RepACCR513", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, col.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(col.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(col.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(col.C_DR_MM_AMT, "DR_MM_AMT")
   Call cls.SetValue(col.C_CR_MM_AMT, "CR_MM_AMT")
   Call cls.SetValue(col.C_CF_DR_MM_AMT, "CF_DR_MM_AMT")
   Call cls.SetValue(col.C_CF_CR_MM_AMT, "CF_CR_MM_AMT")
   
   Call cls.SetValue(col.C_SEQ_NO, "SEQ_NO")
 
   Call mArray.Init(col.C_COUNT)
   For i = 0 To RowCount - 1
      DrMmAmt = Format_Money(cls.GetValue(col.C_DR_MM_AMT))
      CrMmAmt = Format_Money(cls.GetValue(col.C_CR_MM_AMT))
      CfDrAmt = Format_Money(cls.GetValue(col.C_CF_DR_MM_AMT))
      CfCrAmt = Format_Money(cls.GetValue(col.C_CF_CR_MM_AMT))
      
      totDrMmAmt = CDbl(Unformat_Money(DrMmAmt)) + totDrMmAmt
      totCrMmAmt = CDbl(Unformat_Money(CrMmAmt)) + totCrMmAmt
      totCfDrAmt = CDbl(Unformat_Money(CfDrAmt)) + totCfDrAmt
      totCfCrAmt = CDbl(Unformat_Money(CfCrAmt)) + totCfCrAmt
         
      pData(col.C_ACC_NAME) = cls.GetValue(col.C_ACC_NAME)
      pData(col.C_ACC_CODE) = cls.GetValue(col.C_ACC_CODE)
      pData(col.C_DR_MM_AMT) = DrMmAmt
      pData(col.C_CR_MM_AMT) = CrMmAmt
      pData(col.C_CF_DR_MM_AMT) = CfDrAmt
      pData(col.C_CF_CR_MM_AMT) = CfCrAmt
      
      pData(col.C_SEQ_NO) = cls.GetValue(col.C_SEQ_NO)

      mArray.Add pData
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
   Dim i  As Long
   Dim dblTextHieght As Double
   Dim strDetail     As String
   Dim strTmpMonth   As String
   Dim strTmpDay  As String
   
   Dim j  As Long
   Dim seqCount  As Long

   Operate = False
   With mvsp
      HEAD_FORMAT = "<5|<5|^50|<10|^30;"
      DETAIL_FORMAT = "^8|<40|>13|>13|>13|>13;"
      COLUMN_FORMAT = "^8|^40|^26|^0|^!26;"
      COLUMN_FORMAT2 = "^8|^40|^13|^13|^13|^!13;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION

      Call GetData(errcode)

      '/////////////////////////////////StartDoc//////////////////////////////////////

      CurrentSeqName = mParam("SEQ_NAME_FR")

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If

      For i = 1 To mArray.ItemCount
      
         CurrentSeqName = DecodeSEQNo(mArray(i, col.C_SEQ_NO))
         If i > 1 Then .NewPage
            
         seqCount = 0
            
         .TableBorder = tbAll
         .FontBold = G_FONTBOLDDETAIL
         
         totDrMmAmt = 0
         totCrMmAmt = 0
         totCfDrAmt = 0
         totCfCrAmt = 0
         For j = 1 To mArray.ItemCount
         
            If mArray(i, col.C_SEQ_NO) = mArray(j, col.C_SEQ_NO) Then
         
               strDetail = mArray(j, col.C_ACC_CODE) & "|" & mArray(j, col.C_ACC_NAME) & "|" & mArray(j, col.C_DR_MM_AMT) & "|" & _
                                   mArray(j, col.C_CR_MM_AMT) & "|" & mArray(j, col.C_CF_DR_MM_AMT) & "|" & mArray(j, col.C_CF_CR_MM_AMT)
                                   
               totDrMmAmt = totDrMmAmt + val(Unformat_Money(mArray(j, col.C_DR_MM_AMT)))
               totCrMmAmt = totCrMmAmt + val(Unformat_Money(mArray(j, col.C_CR_MM_AMT)))
               totCfDrAmt = totCfDrAmt + val(Unformat_Money(mArray(j, col.C_CF_DR_MM_AMT)))
               totCfCrAmt = totCfCrAmt + val(Unformat_Money(mArray(j, col.C_CF_CR_MM_AMT)))
               
               Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0|0.95|0|0|0|0")
         
               seqCount = seqCount + 1
               
            End If
            
         Next j
         
         i = i + seqCount
         
         .FontBold = True
         strDetail = "|รวม|" & Format_Money(str(totDrMmAmt)) & "|" & Format_Money(str(totCrMmAmt)) & "|" & Format_Money(str(totCfDrAmt)) & "|" & Format_Money(str(totCfCrAmt))
            
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0|0.95|0|0|0|0")
         
         dblTextHieght = 0
         strDetail = "|||||||"
         Call CalTable(mvsp, pcol, DETAIL_FORMAT, strDetail, dblTextHieght)
         Do While (.currentY + (dblTextHieght * 2)) < (.PageHeight - .MarginBottom)
            Call .AddTable(DETAIL_FORMAT, "", strDetail, pcol)
         Loop
      
      Next i
      
      .EndDoc
      
      Call PrintOverlayPageNo(mvsp, , 1250)
      
   End With

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function



