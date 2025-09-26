VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR316"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR316"
Private Const SCREEN_ID = "ACCR316"
Private Const TITLE_NAME = "ใบนำฝากธนาคาร (EF 3)"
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


Private Enum COL
JOURNAL_ID = 0
ORG_NAME
Org_Code
JOURNAL_DATE
JOURNAL_NO
REQ_NO
amt
Remark
TOTAL_TAX_AMT
DUES_AMT
BOOK_BANK_NAME
ROW_COUNT_D
count
End Enum

Private Enum COL_DETAIL
JOURNAL_ID = 0
acc_code
DR_AMT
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
Dim pdata() As String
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
   Call mCArray.Init(COL.count)
   Call mCArray_Detail.Init(COL_DETAIL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_NO", mParam("JOURNAL_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE", DateDMY2YMD(mParam("JOURNAL_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE_TO", DateDMY2YMD(mParam("JOURNAL_DATE_TO"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_TYPE", mParam("BOOK_BANK_TYPE")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A3_RptACCR316", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   RowCount = val(SASDGetValue(gSaSc, rcode, "RECORD_COUNT"))
   Call cls.Init(gSaSc, RowPipe, RowCount, COL.count, rcode)
   
   For i = 0 To RowCount - 1
      ReDim pdata(0 To COL.count) As String
      Call cls.SetValue(i, "RECORD")
      
      pdata(COL.JOURNAL_ID) = cls.GetValue(i)
      pdata(COL.ORG_NAME) = cls.GetValue(i)
      pdata(COL.Org_Code) = cls.GetValue(i)
      pdata(COL.JOURNAL_DATE) = cls.GetValue(i)
      pdata(COL.JOURNAL_NO) = cls.GetValue(i)
      pdata(COL.REQ_NO) = cls.GetValue(i)
      pdata(COL.amt) = cls.GetValue(i)
      pdata(COL.Remark) = cls.GetValue(i)
      pdata(COL.TOTAL_TAX_AMT) = cls.GetValue(i)
      pdata(COL.DUES_AMT) = cls.GetValue(i)
      pdata(COL.BOOK_BANK_NAME) = cls.GetValue(i)

      mCArray.Add pdata
          
      ReDim pdata(0 To COL_DETAIL.count) As String
      rowcount2 = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT[" & i & "]"))
      Call cls2.Init(gSaSc, RowPipe, rowcount2, COL_DETAIL.count, rcode)
      mCArray_Detail.Clear
         
      For j = 0 To rowcount2 - 1
         Call cls2.SetValue(j, "RECORD[" & i & "]")
'         ReDim pData(0 To COL_DETAIL.count) As String
         pdata(COL_DETAIL.JOURNAL_ID) = cls2.GetValue(j)
         pdata(COL_DETAIL.acc_code) = cls2.GetValue(j)
         pdata(COL_DETAIL.DR_AMT) = cls2.GetValue(j)
         mCArray_Detail.Add pdata
'         ReDim pData(COL_DETAIL.count) As String
      Next j
      If j = 0 Then mCArray_Detail.Add pdata
      Call CloneCGridArray(mCArray_Detail, tmpArray)
      mCollection.Add tmpArray
   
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
Dim strFormat As String
Dim curRow As Long
Dim printRemark As String
Dim totTaxAmt As Double

      C_HEAD_FILE_FORMAT = "^100|;"
      HEAD_FORMAT = "^!80|^!20;"
      COLUMN_FORMAT = "^0|^5|^12|^7|^10|^6|^7|^6|^6|^7|^6|^6|^6|^!6;"
      DETAIL_FORMAT = "^5|^12|>7|^10|>6|^7|^6|>6|^7|^6|>6|^6|^6;"

      With mvsp
         .Orientation = C_ORIENTATION
         .MarginTop = G_MARGINTOP
         .MarginBottom = G_MARGINBOTTOM
         .MarginLeft = G_MARGINLEFT
         .MarginRight = G_MARGINRIGHT
         
         m_PWidth = mvsp.PageWidth
         m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
'/////////////////////////////////StartDoc//////////////////////////////////////

         .StartDoc (True)
         
            .FontName = G_FONTNAMEDETAIL
            .FontSize = 14 'G_FONTSIZEDETAIL
            .FontBold = G_FONTBOLDDETAIL
           ' .TableBorder = tbAll
            count = 1
            
            For i = 1 To mCArray.ItemCount
                 printRemark = ""
                   
                .TableBorder = tbNone
                strFormat = "<10|^40|15|^35|;"
                Call .AddTable(strFormat, "", "หน่วยงาน |" & mCArray(i, COL.ORG_NAME) & "|" & " รหัสหน่วยงาน |" & mCArray(i, COL.Org_Code) & "|;", pcol())
                Call DrawDotUnderLine(mvsp, strFormat, 2)
                Call DrawDotUnderLine(mvsp, strFormat, 4)
                Call .AddTable("<10|^40|15|^35|;", "", "วันที่  |" & ThaiLongDate(mCArray(i, COL.JOURNAL_DATE)) & "|" & " เลขที่ |" & mCArray(i, COL.JOURNAL_NO) & "|;", pcol())
                Call DrawDotUnderLine(mvsp, "<10|^40|15|^35|;", 2)
                Call DrawDotUnderLine(mvsp, "<10|^40|15|^35|;", 4)
                Call .AddTable("<20|^80|;", "", "เลขที่ใบแจ้งการเครดิต|;", pcol())
                Call DrawDotUnderLine(mvsp, "<20|^80|;", 2)
                Call .AddTable("<25|^75|;", "", "เลขที่เอกสารของกรมบัญชีกลาง|;", pcol())
                Call DrawDotUnderLine(mvsp, "<25|^75|;", 2)
                Call .AddTable("<12|<88|;", "", "บัญชีธนาคาร|" & mCArray(i, COL.BOOK_BANK_NAME) & "|;", pcol())
                Call DrawDotUnderLine(mvsp, "<12|<88|;", 2)

                Call .FreeLine
                .TableBorder = tbAll
                
                If mCArray(i, COL.TOTAL_TAX_AMT) <> "" Then
                  printRemark = Format_Money(mCArray(i, COL.TOTAL_TAX_AMT))
               ElseIf mCArray(i, COL.TOTAL_TAX_AMT) <> "" And mCArray(i, COL.Remark) <> "" Then
                  printRemark = printRemark & " (" & mCArray(i, COL.Remark) & ")"
               ElseIf mCArray(i, COL.Remark) <> "" Then
                  printRemark = printRemark & mCArray(i, COL.Remark)
               End If
               
               totTaxAmt = val(mCArray(i, COL.TOTAL_TAX_AMT))
                Call .AddTable("^50|^20|^30|;", "", "เลขที่ฎีกา|จำนวนเงิน|หมายเหตุ|;", pcol())
                Call .AddTable("<50|>20|>30|;", "", mCArray(i, COL.REQ_NO) & "|" & Format_Money(mCArray(i, COL.amt)) & "|" & Format_Money(mCArray(i, COL.TOTAL_TAX_AMT)) & "|;", pcol())
                
                For j = 1 To 5
                   Call .AddTable("<50|>20|<30|;", "", "|||;", pcol())
                Next j
                
                Call .AddTable("^50|>20|>30|;", "", "รวม|" & Format_Money(mCArray(i, COL.amt)) & "|" & Format_Money(str(totTaxAmt)) & "|;", pcol())
                
                '--------------------------------------------------------------------------------------------------
                .TableBorder = tbNone
                Call .FreeLine
                Call .AddTable("^100|;", "", "รายละเอียดผังบัญชี|;", pcol())
                
                Call DrawLineHorizonSpecial(mvsp, pcol(), "!25|^!50|25|;", 2, 2)
                Call .AddTable("!25|^!50|25|;", "", "|ระบบธุรกิจ||;", pcol())
                Call DrawLineHorizonSpecial(mvsp, pcol(), "!25|^!50|25|;", 2, 2)
                Call .AddTable("!25|!^25|!^25|25|;", "", "|เลขที่บัญชี|บาท||;", pcol())
                Call DrawLineHorizonSpecial(mvsp, pcol(), "!25|^!50|25|;", 2, 2)
                
                
                Set mCArray_Detail = mCollection(i)
                For j = 1 To mCArray_Detail.ItemCount
                   Call .AddTable("!25|!^25|!>25|25|;", "", "|" & mCArray_Detail(j, COL_DETAIL.acc_code) & "|" & Format_Money(mCArray_Detail(j, COL_DETAIL.DR_AMT)) & "||;", pcol())
                   Call DrawLineHorizonSpecial(mvsp, pcol(), "!25|^!50|25|;", 2, 2)
                   curRow = j
                Next j
                
                'If j <> 6 Then
                For j = (curRow + 1) To 6
                   Call .AddTable("!25|!^25|!>25|25|;", "", "|" & "|" & "||;", pcol())
                   Call DrawLineHorizonSpecial(mvsp, pcol(), "!25|^!50|25|;", 2, 2)
                Next j
                ' End If
                
                '--------------------------------------------------------------------------------------------------
                
                Call .FreeLine
                Call .AddTable("<8|^35|^7|<10|^35|^5;", "", "ผู้จัดทำ|||ผู้ตรวจสอบ||;", pcol())
                Call DrawDotUnderLine(mvsp, "<8|^35|^7|<10|^35|^5;", 2)
                Call DrawDotUnderLine(mvsp, "<8|^35|^7|<10|^35|^5;", 5)
                
                If mCArray(i + 1, COL.ORG_NAME) <> "" Then .NewPage
            
             Next i
             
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


Private Sub mVSP_EndPage()
   'Call PrintFooterGlobal(mvsp, SCREEN_ID)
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
   
   Dim TmpY_BF As Double
   Dim TmpY_AF As Double
   Dim TmpFontSize As Long
   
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
      Call .AddTable("!85|^!15|;", "", "|แบบ EF 3|;", pcol())
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!85|^!15|;", 2, 2)
      
      Call .AddTable("^100|;", "", "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|;", pcol())
      strDate = "วันที่พิมพ์ : " & GetServerUserDate(True)
      
      .StartTable
         'Call .AddTable("^10|^80|>10|;", "", "|" & " ใบนำฝากธนาคาร " & "|" & ";", pcol())
         Call .AddTable_MAdj("^25|^50|>25|;", "|" & " ใบนำฝากธนาคาร " & "|" & strDate & ";", pcol(), "0|0|1.6|;")

         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
         Call .TableCell(taRightMiddle, tcAlign, 1, 3)
      .EndTable

      Call .FreeLine
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_NewPage", gErrhandler.LastErrMsg
End Sub




