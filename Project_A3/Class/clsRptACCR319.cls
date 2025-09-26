VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR319"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR319"
Private Const SCREEN_ID = "ACCR319"
Private Const TITLE_NAME = "บัญชีย่อยลูกหนี้เงินรองจ่าย (EF23)"
Private Const C_ORIENTATION = orPortrait

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"
Private HEAD_FORMAT As String
Private mCArray_Detail As CgrdArray
Private mCArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private sLAST_DATE As String
Private mCollection As Collection
Dim RowCount As Long
Dim tmpi As Long
Dim tmphead As String
Dim sTmpStr As String
Dim iRowCount As Integer
Private borrowName As String


Private Enum col
RECORD_COUNT
BORROW_NAME
DOC_DATE
doc_no
Description
DR_AMT
CR_AMT
REMAIN_AMT
DUE_DATE
count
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
   Set mCArray = Nothing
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
   
'   Set mcgrdArray = RHS
'   mcgrdArray.Init (CONST_COL_COUNT)
   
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

'   Set mcgrdArray = New CgrdArray
       
     Call GetData(errcode)
   If errcode = RET_OK Or errcode = RET_DATA_NOT_FOUND Then
   Call PrintDetail
   Previews = True
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim RowCount As Long
Dim rowcount2 As Long
Dim tmpArray As CgrdArray
GetData = False
   
   Set mCArray_Detail = New CgrdArray
   Set mCArray = New CgrdArray
   Set mCollection = New Collection
   
   Set tmpArray = New CgrdArray
   Call mCArray.Init(col.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CARD_ID", mParam("CARD_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", mParam("DOC_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BORROW_NAME", mParam("BORROW_NAME")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR319", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, col.count, rcode)
   Call cls.SetValue(col.BORROW_NAME, "BORROW_NAME")
   Call cls.SetValue(col.DOC_DATE, "DOC_DATE")
   Call cls.SetValue(col.doc_no, "DOC_NO")
   Call cls.SetValue(col.Description, "DESCRIPTION")
   Call cls.SetValue(col.DR_AMT, "DR_AMT")
   Call cls.SetValue(col.CR_AMT, "CR_AMT")
   Call cls.SetValue(col.REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(col.DUE_DATE, "DUE_DATE")

   
   'Output
   For i = 0 To RowCount - 1
      ReDim pData(col.count) As String
      ReDim pData(0 To col.count) As String
      pData(col.BORROW_NAME) = cls.GetValue(col.BORROW_NAME)
      pData(col.DOC_DATE) = cls.GetValue(col.DOC_DATE)
      pData(col.doc_no) = cls.GetValue(col.doc_no)
      pData(col.Description) = cls.GetValue(col.Description)
      pData(col.DR_AMT) = cls.GetValue(col.DR_AMT)
      pData(col.CR_AMT) = cls.GetValue(col.CR_AMT)
      pData(col.REMAIN_AMT) = cls.GetValue(col.REMAIN_AMT)
      pData(col.DUE_DATE) = cls.GetValue(col.DUE_DATE)
      mCArray.Add pData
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

Private Sub PrintHeader(brName As String)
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
   Dim strprint As String
   
   With mvsp
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP
      Call .FreeLine
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!85|^!15|;", 2, 2)
      Call .AddTable("!85|^!15|;", "", "|แบบ EF 23|;", pcol())
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!85|^!15|;", 2, 2)
      
      Call .AddTable("^100|;", "", "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|;", pcol())
      strDate = "วันที่พิมพ์ : " & GetServerUserDate(True)
      
      .StartTable
         'Call .AddTable("^10|^80|>10|;", "", "|" & " บัญชีย่อยลูกหนี้เงินรองจ่าย " & "|" & ";", pcol())
         Call .AddTable_MAdj("^25|^50|>25|;", "|" & " บัญชีย่อยลูกหนี้เงินรองจ่าย " & "|" & strDate & ";", pcol(), "0|0|1.6|;")

         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
         Call .TableCell(taRightMiddle, tcAlign, 1, 3)
         
      .EndTable

    '  Call .AddTable("^100|;", "", "วันที่ " & ThaiLongDate(DateDMY2YMD(mParam("FROM_DOC_DATE"))) & " - " & ThaiLongDate(DateDMY2YMD(mParam("TO_DOC_DATE"))) & "|;", pcol())
      Call .FreeLine
      
           
      .FontSize = G_FONTSIZEHEADER + 2
      .FontBold = False
       .TableBorder = tbNone
      strFormat = "<10|^40|15|^35|;"
      Call .AddTable(strFormat, "", "ชื่อผู้ยืม |" & brName & "|" & " ปีงบประมาณ |" & mParam("BUDGET_YEAR") & "|;", pcol())
      Call DrawDotUnderLine(mvsp, strFormat, 2)
      Call DrawDotUnderLine(mvsp, strFormat, 4)
      
      .FreeLine
      
      .TableBorder = tbAll
       strprint = "วันที่|เลขที่เอกสาร|รายละเอียด|เดบิต|เครดิต|ยอด" & vbNewLine & "คงเหลือ|วันครบกำหนด|หมาย" & vbNewLine & "เหตุ"
         Call .AddTable(COLUMN_FORMAT, "", strprint, pcol())
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail()
On Error GoTo ErrHandle
Dim pic As IPictureDisp
Dim i As Long
Dim j As Long
Dim strprint As String
Dim pcol() As Long
Dim tmpDate As String
Dim strDate As String
Dim oldReqname As String
Dim count As Long
Dim sum(0 To 6) As Double
Dim strFormat As String

borrowName = mCArray(1, col.BORROW_NAME)

   C_HEAD_FILE_FORMAT = "^100|;"
   HEAD_FORMAT = "^!80|^!20;"
   COLUMN_FORMAT = "^12|^15|^20|^10|^10|^10|^12|^11;"
   DETAIL_FORMAT = "^12|^15|<20|>10|>10|>10|^12|^11;"

   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
'/////////////////////////////////StartDoc//////////////////////////////////////

      iRowCount = 1
      .StartDoc (True)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      count = 1
         
      
      sum(0) = 0
      iRowCount = 1
      For i = 1 To mCArray.ItemCount
         If borrowName <> mCArray(i, col.BORROW_NAME) Then
            Call printBlankRow(iRowCount, pcol())
            borrowName = mCArray(i, col.BORROW_NAME)
            .NewPage
            sum(0) = 0
         End If
         borrowName = mCArray(i, col.BORROW_NAME)
         sum(0) = sum(0) + ToDbl(mCArray(i, col.DR_AMT)) - ToDbl(mCArray(i, col.CR_AMT))
         strprint = ThaiShortDate(mCArray(i, col.DOC_DATE)) & "|" & mCArray(i, col.doc_no) & "|" & _
         mCArray(i, col.Description) & "|" & _
         Format_Money(mCArray(i, col.DR_AMT)) & "|" & Format_Money(mCArray(i, col.CR_AMT)) & "|" & _
         Format_Number(sum(0)) & "|" & ThaiShortDate(mCArray(i, col.DUE_DATE)) & "||;"
         Call .AddTable_MAdj(DETAIL_FORMAT, "" & strprint, pcol(), "")
         iRowCount = iRowCount + 1
      Next i
        
      Call printBlankRow(iRowCount, pcol())

      .EndDoc
' Call PrintOverlayPageNo(mVSP)
      
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub printBlankRow(pRow As Integer, pcol() As Long)
On Error GoTo ErrHandle
   
   Dim j As Integer

   If pRow < 10 Then
      For j = pRow To 10
       Call mvsp.AddTable_MAdj(DETAIL_FORMAT, "" & "|||||||", pcol(), "")
      Next j
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printBlankRow")
   Err.Raise gErrhandler.LastErrNo, "printBlankRow", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Call PrintHeader(borrowName)
'   Dim TextAlign As TextAlignSettings
'   Dim blnFItalic As Boolean
'   Dim blnFUnderLine As Boolean
'   Dim blnFBold As Boolean
'   Dim intFSize As Integer
'   Dim tblBorder As TableBorderSettings
'   Dim strBudget As String
'   Dim strDate As String
'   Dim pCol() As Long
'   Dim strFormat As String
'
'   With mVSP
'      blnFBold = .FontBold
'      intFSize = .FontSize
'      tblBorder = .TableBorder
'
'
'      .TableBorder = tbNone
'
'      .FontName = G_FONTNAMETOP
'      .FontSize = G_FONTSIZETOP + 4
'      .FontBold = G_FONTBOLDTOP
'      Call .FreeLine
'      Call DrawLineHorizonSpecial(mVSP, pCol(), "!85|^!15|;", 2, 2)
'      Call .AddTable("!85|^!15|;", "", "|แบบ EF 23|;", pCol())
'      Call DrawLineHorizonSpecial(mVSP, pCol(), "!85|^!15|;", 2, 2)
'
'      Call .AddTable("^100|;", "", "ส่วนบริหารเครื่องจักรกล สำนักเครื่องกลและสื่อสาร กรมทางหลวง|;", pCol())
'
'      .StartTable
'         Call .AddTable("^10|^80|>10|;", "", "|" & " บัญชีย่อยลูกหนี้เงินรองจ่าย " & "|" & ";", pCol())
'
'         Call .TableCell(False, tcFontBold, 1, 3)
'         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
'      .EndTable
'
'    '  Call .AddTable("^100|;", "", "วันที่ " & ThaiLongDate(DateDMY2YMD(mParam("FROM_DOC_DATE"))) & " - " & ThaiLongDate(DateDMY2YMD(mParam("TO_DOC_DATE"))) & "|;", pcol())
'      Call .FreeLine
'
'
'      .TableBorder = tblBorder
'      .FontSize = intFSize
'      .FontBold = blnFBold
'   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_NewPage", gErrhandler.LastErrMsg
End Sub





