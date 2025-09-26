VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR329"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const SCREEN_ID = "ACCR329"
Private Const TITLE_NAME As String = "ทะเบียนคุมการรับ  -  จ่ายเงินสด"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT     As String
Private COLUMN_FORMAT   As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT   As String
Private FOOTER_FORMAT   As String

Private mArray  As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam          As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage     As Boolean
Private mblnBfooter     As Boolean
Private mFlagSortItem   As Boolean
Private MODULE_NAME     As String
Dim strprint  As String
Dim pcol()  As Long
Dim OldEQTypeCode       As String
Dim OldRentCode         As String
Dim totReceive          As Double
Dim totExpend          As Double
Dim totRemain As Double

Dim CurrentSeqName As String

Private Enum col
   C_DOC_NO
   C_DETAIL
   C_DETAIL_LIST
   C_RECEIVE_AMT
   C_EXPEND_AMT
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

         Call PrintFooterGlobal(mvsp, SCREEN_ID)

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
      Call .AddTable("^100|;", "", "เงินทุนหมุนเวียนค่าเครื่องจักรกล ของกรมทางหลวง|;", pcol())
      Call .AddTable(HEAD_FORMAT, "", "|ทะเบียนคุมการรับ  -  จ่ายเงินสด|;", pcol())
      
      .StartTable
         Call .AddTable(HEAD_FORMAT, "", "|ประจำวันที่ " & mParam("SRH_DATE") & "|วันที่พิมพ์: " & GetServerUserDate(True) & ";", pcol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
      
      Call .FreeLine
      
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

   Dim pcol()    As Long
   Dim tbdTemp    As TableBorderSettings

   Dim sTableHead As String
   Dim dblTmpCurY As Double
   Dim i  As Long
   If Not mblnPrintHeader Then Exit Sub

   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True

   tbdTemp = mvsp.TableBorder
   
   mvsp.TableBorder = tbColumns
   
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 4)
   dblTmpCurY = mvsp.currentY
   strprint = "เลขที่เอกสารอ้างอิง|รับ - จ่าย|รายการ|จำนวนเงิน "
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol, "")
'   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 1)
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 4, 4)
   strprint = "ใบยืม/ใบเสร็รับเงิน|||รับ|จ่าย|คงเหลือ"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strprint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 4)
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 1, dblTmpCurY, mvsp.currentY)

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
   Dim RowCount  As Long
   Dim pData(0 To col.C_COUNT) As String
   Dim i As Long
   Dim strprint  As String
   Dim pcol()    As Long
   Dim cls   As clsPipeData
   Dim totRcAmt   As String
   Dim totExpAmt   As String
   Dim totRemainAmt As String

   totReceive = 0
   totExpend = 0

   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_DATE", DateDMY2YMD(mParam("SRH_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_TYPE", mParam("SRH_TYPE")) Then GoTo BEFORE_EXIT
      
   If Not CallService(gSaSc, "A3_RptACCR329", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, col.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(col.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(col.C_DETAIL, "DETAIL")
   Call cls.SetValue(col.C_DETAIL_LIST, "DETAIL_LIST")
   Call cls.SetValue(col.C_RECEIVE_AMT, "RECEIVE_AMT")
   Call cls.SetValue(col.C_EXPEND_AMT, "EXPEND_AMT")
   Call cls.SetValue(col.C_REMAIN_AMT, "REMAIN_AMT")
    
   Call mArray.Init(col.C_COUNT)
   For i = 0 To RowCount - 1
      totRcAmt = cls.GetValue(col.C_RECEIVE_AMT)
      totExpAmt = cls.GetValue(col.C_EXPEND_AMT)
      totRemainAmt = cls.GetValue(col.C_REMAIN_AMT)
      
      totReceive = val(totRcAmt) + totReceive
      totExpend = val(totExpAmt) + totExpend
      totRemain = val(totRemainAmt) + totRemain
      
      pData(col.C_DOC_NO) = cls.GetValue(col.C_DOC_NO)
      pData(col.C_DETAIL) = cls.GetValue(col.C_DETAIL)
      pData(col.C_DETAIL_LIST) = cls.GetValue(col.C_DETAIL_LIST)
      pData(col.C_RECEIVE_AMT) = Format_Money(totRcAmt)
      pData(col.C_EXPEND_AMT) = Format_Money(totExpAmt)
      pData(col.C_REMAIN_AMT) = Format_Money(totRemainAmt)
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
      DETAIL_FORMAT = "^11|<23|<27|>13|>13|>13;"
      COLUMN_FORMAT = "^11|^23|^27|^!39;"
      COLUMN_FORMAT2 = "^11|^23|^27|^13|^13|^!13;"
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION

      Call GetData(errcode)

      '/////////////////////////////////StartDoc//////////////////////////////////////

'      CurrentSeqName = mParam("SEQ_NAME")

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If

      .TableBorder = tbAll
      .FontBold = G_FONTBOLDDETAIL
      
      For i = 1 To mArray.ItemCount
         strDetail = mArray(i, col.C_DOC_NO) & "|" & mArray(i, col.C_DETAIL) & "|" & mArray(i, col.C_DETAIL_LIST) & "|" & _
                             mArray(i, col.C_RECEIVE_AMT) & "|" & mArray(i, col.C_EXPEND_AMT) & "|" & mArray(i, col.C_REMAIN_AMT)
         If mArray(i, col.C_DETAIL_LIST) = "ยอดยกมา" Then
               Call .AddTable_MAdj("^11|<23|>27|>13|>13|>13;", strDetail, pcol, "0|0|0.9|0|0|0")
         Else
               Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0|0|0.9|0|0|0")
         End If
         
      Next i
      
      totRemain = totRemain + totReceive - totExpend
         
      .FontBold = True
      strDetail = "||รวมทั้งสิ้น|" & Format_Money(str(totReceive)) & "|" & Format_Money(str(totExpend)) & "|" & Format_Money(str(totRemain))
      Call .AddTable_MAdj("^11|<23|>27|>13|>13|>13;", strDetail, pcol, "0|0|0.9|0|0|0")
      .currentY = .currentY + 35
      Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 4, 6)
      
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

