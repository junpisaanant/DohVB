VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCF224"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False


Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME = "แบบ EF 24"
Private Const SCREEN_ID = "ACCF224"
Private Const C_ORIENTATION = orPortrait


Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String
Private Enum COL
   BAIL_FLAG_NAME = 0
   doc_date
   RCP_NO
   RCP_NO_DESC
   REF_DOC_NO
   CRT_AMT
   BAIL_TYPE
   Remark
   BAIL_FLAG
   BAIL_TYPE_NAME
   Description
   DABIT_AMT
   CREDIT_AMT
   TOTAL_AMT
   WD_DOC_NO
   count
End Enum

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private MODULE_NAME As String
Private mStartY As Double
Private pcol() As Long
Private mCreditorName As String
Private mCreditorAddr As String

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
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub


Private Sub OnMvspNewPage()
On Error GoTo ErrHandle
 Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim pcol() As Long
   Dim pData() As String
   Dim strFormat As String
   Dim strPrint As String
   Dim strDate As String
   Dim txtHiPerLine As Double
   Dim row As Long
   Dim i As Double
   Dim tmpY1 As Double
   Dim tmpY2 As Double
   
   With mvsp
      
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
            
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP
      
      
      .FontBold = True
      
      strFormat = ">!85|^!15;"
      strPrint = TITLE_NAME
      Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 2, 2)
      Call .AddTable_MAdj(strFormat, "|" & strPrint, pcol, "")
      Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 2, 2)
      
      .FontSize = 18
      strFormat = "^100|;"
      strPrint = "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|;"
      Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
      
      .StartTable
        strPrint = "บัญชีย่อยเงินประกันสัญญา"
        strDate = "วันที่พิมพ์ : " & GetServerUserDate(True)
        'Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
        Call .AddTable_MAdj("<25|^50|>25;", "|" & strPrint & "|" & strDate & ";", pcol(), "0|0|1.6|;")
        
        Call .TableCell(False, tcFontBold, 1, 3)
        Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
        Call .TableCell(taRightMiddle, tcAlign, 1, 3)
      .EndTable
      
      .FreeLine
      .FontSize = 16
      .FontBold = True
      
      strFormat = "10|<12|<78;"
      strPrint = "|ชื่อผู้รับจ้าง|" & mCreditorName & ";"
      .StartTable
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
         Call .TableCell(False, tcFontBold, 1, 3)
      .EndTable
      Call DrawUnderline(mvsp, "S", strFormat, 3, 3)
      txtHiPerLine = 0
      Call CalTable(mvsp, pcol, strFormat, strPrint, txtHiPerLine)
      
      
      strFormat = "10|<10|<80;"
      strPrint = "|สถานที่|" & mCreditorAddr & ";"
      tmpY1 = .currentY
      .StartTable
         Call .AddTable_MAdj(strFormat, strPrint, pcol, "")
         Call .TableCell(False, tcFontBold, 1, 3)
      .EndTable
      tmpY2 = .currentY
      Call CalText(mvsp, strFormat, strPrint, 3, pData)
      i = tmpY1 + txtHiPerLine
      For row = 0 To UBound(pData)
         .currentY = i
         Call DrawUnderline(mvsp, "S", strFormat, 3, 3)
         i = Fix(i + txtHiPerLine)
      Next row
      .currentY = tmpY2
               
         
         
      .FreeLine
      .TableBorder = tbAll
      .FontSize = G_FONTSIZEHEADER
      strPrint = "วันที่|เลขที่เอกสาร|รายละเอียด|เดบิต|เครดิต|ยอดคงเหลือ|หมายเหตุ"
      Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol, "")
      
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

   
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnMvspNewPage")
   err.Raise gErrhandler.LastErrNo, "OnMvspNewPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   
   Call OnMvspNewPage
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pcol() As Long
Dim cls As clsPipeData
Dim RowCount As Long
Dim i As Long
Dim pData() As String
Dim totalAmt As Double
   GetData = False
   
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc
   
   Set mArray = New CgrdArray
   Call mArray.Init(COL.count)
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREDITOR_ID", mParam("CREDITOR_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_RepACCF224", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   
   
   mCreditorName = gSaSc.SASDGetValue(rcode, "CREDITOR_NAME")
   mCreditorAddr = gSaSc.SASDGetValue(rcode, "CREDITOR_ADDR")

   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode) Then GetData = True: GoTo BEFORE_EXIT
   Call cls.SetValue(COL.BAIL_FLAG, "BAIL_FLAG")
   Call cls.SetValue(COL.BAIL_FLAG_NAME, "BAIL_FLAG_NAME")
   Call cls.SetValue(COL.BAIL_TYPE, "BAIL_TYPE")
   Call cls.SetValue(COL.BAIL_TYPE_NAME, "BAIL_TYPE_NAME")
   Call cls.SetValue(COL.CRT_AMT, "CRT_AMT")
   Call cls.SetValue(COL.doc_date, "DOC_DATE")
   Call cls.SetValue(COL.RCP_NO, "RCP_NO")
   Call cls.SetValue(COL.REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.Remark, "REMARK")
   Call cls.SetValue(COL.WD_DOC_NO, "WD_DOC_NO")
   
   totalAmt = 0
   
   For i = 1 To RowCount
      ReDim pData(0 To COL.count) As String
      pData(COL.BAIL_FLAG) = cls.GetValue(COL.BAIL_FLAG)
      pData(COL.BAIL_FLAG_NAME) = cls.GetValue(COL.BAIL_FLAG_NAME)
      pData(COL.BAIL_TYPE) = cls.GetValue(COL.BAIL_TYPE)
      pData(COL.BAIL_TYPE_NAME) = cls.GetValue(COL.BAIL_TYPE_NAME)
      pData(COL.CRT_AMT) = Format_Money(cls.GetValue(COL.CRT_AMT))
      pData(COL.doc_date) = ThaiDate(cls.GetValue(COL.doc_date))
      pData(COL.RCP_NO) = cls.GetValue(COL.RCP_NO)
      pData(COL.REF_DOC_NO) = cls.GetValue(COL.REF_DOC_NO)
      pData(COL.Remark) = cls.GetValue(COL.Remark)
      pData(COL.WD_DOC_NO) = cls.GetValue(COL.WD_DOC_NO)
      
      If pData(COL.BAIL_FLAG) = "RP" Or pData(COL.BAIL_FLAG) = "CF" Then
         pData(COL.DABIT_AMT) = pData(COL.CRT_AMT)
         pData(COL.CREDIT_AMT) = ""
         totalAmt = totalAmt + StrToDbl(pData(COL.CRT_AMT))
         
         pData(COL.RCP_NO_DESC) = pData(COL.WD_DOC_NO)
         pData(COL.Description) = pData(COL.BAIL_FLAG_NAME) & pData(COL.BAIL_TYPE_NAME) & "อ้างอิงใบเสร็จรับเงิน " & pData(COL.RCP_NO)
         pData(COL.Description) = pData(COL.Description) & " (สัญญาเลขที่ " & pData(COL.REF_DOC_NO) & " )"
      Else
         pData(COL.DABIT_AMT) = ""
         pData(COL.CREDIT_AMT) = pData(COL.CRT_AMT)
         totalAmt = totalAmt - StrToDbl(pData(COL.CRT_AMT))
         pData(COL.RCP_NO_DESC) = pData(COL.RCP_NO)
         
      pData(COL.Description) = pData(COL.BAIL_FLAG_NAME) & pData(COL.BAIL_TYPE_NAME) & "อ้างอิงสัญญาเลขที่ " & pData(COL.REF_DOC_NO)
         
      End If
      pData(COL.TOTAL_AMT) = Format_Money(CStr(Abs(totalAmt)))
           
      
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
Dim strFormat As String
Dim Wingdings2  As String
Dim CHK  As String
Dim nonChk  As String
Dim pData() As String
Dim row As Long
Dim i As Double
Dim tmpY1 As Double
Dim tmpY2 As Double
Dim txtHiPerLine As Double
Dim strPrint As String

   Operate = False
      With mvsp
      DETAIL_FORMAT = "^13|^18|<35|>13|>13|>13|<10;"
      COLUMN_FORMAT = "^13|^18|^35|^13|^13|^13|^10;"
      
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      
      If Not GetData(errcode) Then Exit Function
      
      .StartDoc (True)

      .TableBorder = tbAll
      
      For i = 1 To mArray.ItemCount
         .FontSize = G_FONTSIZEHEADER
         strPrint = mArray(i, COL.doc_date) & "|"
         strPrint = strPrint & mArray(i, COL.RCP_NO_DESC) & "|"
         strPrint = strPrint & mArray(i, COL.Description) & "|"
         strPrint = strPrint & mArray(i, COL.DABIT_AMT) & "|"
         strPrint = strPrint & mArray(i, COL.CREDIT_AMT) & "|"
         strPrint = strPrint & mArray(i, COL.TOTAL_AMT) & "|"
         strPrint = strPrint & mArray(i, COL.Remark) & "|"
         
         Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pcol, "0|0|0.9|0|0|0|0")
      Next i

      'for draw blank table to the end of the page
      Do While .currentY < (.PageHeight - (.MarginBottom + 500))
         Call .AddTable(DETAIL_FORMAT, "", "||||||", pcol)
      Loop
      
      .EndDoc
      
      
      End With
      
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function





