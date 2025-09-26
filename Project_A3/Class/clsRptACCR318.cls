VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR318"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR318"
Private Const SCREEN_ID = "ACCR318"
Private Const TITLE_NAME = "ใบสำคัญเงินสดรับ (EF 8)"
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
Dim Rowcount As Long
Dim tmpi As Long
Dim tmphead As String
Dim sTmpStr As String


Private Enum COL
JOURNAL_ID
ORG_NAME
ORG_CODE
JOURNAL_DATE
JOURNAL_NO
RECEIVE_FROM
AMT
doc_no
Remark
ROW_COUNT_D
count
End Enum

Private Enum COL_DETAIL
JOURNAL_ID
acc_code = 0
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

Private Function clsReport_ExcelPrint(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errCode As Long) As Boolean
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

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle

'   Set mcgrdArray = New CgrdArray
       
     Call GetData(errCode)
   If errCode = RET_OK Or errCode = RET_DATA_NOT_FOUND Then
   Call PrintDetail
   Previews = True
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim Rowcount As Long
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
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE", DateDMY2YMD(mParam("JOURNAL_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE_TO", DateDMY2YMD(mParam("JOURNAL_DATE_TO"))) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR318", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RECORD_COUNT"))
   Call cls.Init(gSaSc, RowPipe, Rowcount, COL.count, rcode)
   
   For i = 0 To Rowcount - 1
   ReDim pData(COL.count) As String
   ReDim pData(0 To COL.count) As String
   Call cls.SetValue(i, "RECORD")
   
   
       pData(COL.JOURNAL_ID) = cls.GetValue(i)
       pData(COL.ORG_NAME) = cls.GetValue(i)
       pData(COL.ORG_CODE) = cls.GetValue(i)
       pData(COL.JOURNAL_DATE) = cls.GetValue(i)
       pData(COL.JOURNAL_NO) = cls.GetValue(i)
       pData(COL.RECEIVE_FROM) = cls.GetValue(i)
       pData(COL.AMT) = cls.GetValue(i)
       pData(COL.doc_no) = cls.GetValue(i)
       pData(COL.Remark) = cls.GetValue(i)
       
       mCArray.Add pData
       
      ReDim pData(0 To COL_DETAIL.count) As String
      rowcount2 = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT[" & i & "]"))
      Call cls2.Init(gSaSc, RowPipe, rowcount2, 1, rcode)
      
      mCArray_Detail.Clear
       For j = 0 To rowcount2 - 1
         Call cls2.SetValue(j, "RECORD[" & i & "]")
            pData(COL_DETAIL.JOURNAL_ID) = cls2.GetValue(j)
            pData(COL_DETAIL.acc_code) = cls2.GetValue(j)
            pData(COL_DETAIL.DR_AMT) = cls2.GetValue(j)
            
            mCArray_Detail.Add pData
       Next j
       If j = 0 Then mCArray_Detail.Add pData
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
               
               .TableBorder = tbNone
               strFormat = "<10|^40|15|^35|;"
               .StartTable
                  Call .AddTable(strFormat, "", "หน่วยงาน |" & mCArray(i, COL.ORG_NAME) & "|" & "รหัสหน่วยงาน |" & mCArray(i, COL.ORG_CODE) & "|;", pcol())
                  Call .TableCell(True, tcFontBold, 1, 1)
                  Call .TableCell(True, tcFontBold, 1, 3)
               .EndTable
               Call DrawDotUnderLine(mvsp, strFormat, 2)
               Call DrawDotUnderLine(mvsp, strFormat, 4)
               
               .StartTable
                  Call .AddTable("<11|^40|<9|^40|;", "", "วัน, เดือน, ปี|" & ThaiLongDate(mCArray(i, COL.JOURNAL_DATE)) & "|" & "เลขที่|" & mCArray(i, COL.JOURNAL_NO) & "|;", pcol())
                  Call .TableCell(True, tcFontBold, 1, 1)
                  Call .TableCell(True, tcFontBold, 1, 3)
               .EndTable
               Call DrawDotUnderLine(mvsp, "<11|^40|9|^40|;", 2)
               Call DrawDotUnderLine(mvsp, "<11|^40|9|^40|;", 4)
               
               strFormat = "<10|<90|;"
               .StartTable
                  Call .AddTable(strFormat, "", "รับจาก |" & mCArray(i, COL.RECEIVE_FROM) & "|;", pcol())
                  Call .TableCell(True, tcFontBold, 1, 1)
               .EndTable
               Call DrawDotUnderLine(mvsp, strFormat, 2)
               
               .StartTable
                  Call .AddTable(strFormat, "", "จำนวนเงิน |" & Format_Money(mCArray(i, COL.AMT)) & "|;", pcol())
                  Call .TableCell(True, tcFontBold, 1, 1)
               .EndTable
               Call DrawDotUnderLine(mvsp, strFormat, 2)
               
               .StartTable
                  Call .AddTable("<17|<83;", "", "เลขที่เอกสารอ้างอิง|" & mCArray(i, COL.doc_no), pcol())
                  Call .TableCell(True, tcFontBold, 1, 1)
               .EndTable
               Call DrawDotUnderLine(mvsp, "<17|^83;", 2)
               
               strFormat = "<15|<85|;"
               
               .StartTable
                  Call .AddTable(strFormat, "", "รายละเอียด |" & mCArray(i, COL.Remark) & "|;", pcol())
                  Call .TableCell(True, tcFontBold, 1, 1)
               .EndTable
               Call DrawDotUnderLine(mvsp, "<15|^85|;", 2)
               
               For j = 1 To 4
                  Call .AddTable(strFormat, "", "||;", pcol())
                  Call DrawDotUnderLine(mvsp, "<15|^85|;", 2)
               Next j

               
               Call .FreeLine
'               .TableBorder = tbAll
'
'               Call .AddTable("^60|^20|^20|;", "", "วันที่|จำนวนเงิน|หมายเหตุ|;", pCol())
'               Call .AddTable("<60|>20|<20|;", "", mCArray(i, COL.REQ_NO) & "|" & Format_Money(mCArray(i, COL.AMT)) & "|" & mCArray(i, COL.Remark) & "|;", pCol())
'
'               For j = 1 To 5
'               Call .AddTable("<60|>20|<20|;", "", "|||;", pCol())
'               Next j
'               Call .AddTable("^60|>20|^20|;", "", "รวม|" & Format_Money(mCArray(i, COL.AMT)) & "||;", pCol())
               
                 '--------------------------------------------------------------------------------------------------
               .TableBorder = tbNone
               .FontBold = True
               
               Call .FreeLine
               Call .AddTable("^100|;", "", "รายละเอียดผังบัญชี|;", pcol())
            
            .TableBorder = tbColumns
            
            Call DrawLineHorizonSpecial(mvsp, pcol, "^25|^50|^25;", 2, 2)
            Call .AddTable("^!25|^50|^25;", "", "|ระบบธุรกิจ|;", pcol())
            Call DrawLineHorizonSpecial(mvsp, pcol, "^25|^50|^25;", 2, 2)
            
            Call .AddTable("^!25|^25|^25|^25;", "", "|เลขที่บัญชี|บาท|", pcol())
            Call DrawLineHorizonSpecial(mvsp, pcol, "^25|^50|^25;", 2, 2)
                                    
            .FontBold = False
            Set mCArray_Detail = mCollection(i)
            For j = 1 To mCArray_Detail.ItemCount
               Call .AddTable("^25|^25|>25|^25;", "", "|" & mCArray_Detail(j, COL_DETAIL.acc_code) & "|" & Format_Money(mCArray_Detail(j, COL_DETAIL.DR_AMT), , , False) & "|", pcol())
               Call DrawLineHorizonSpecial(mvsp, pcol, "^25|^50|^25;", 2, 2)
               curRow = j
            Next j
            
            For j = (curRow + 1) To 6
               Call .AddTable("^25|^25|^25|^25;", "", "|||", pcol())
               Call DrawLineHorizonSpecial(mvsp, pcol, "^25|^50|^25;", 2, 2)
            Next j
               
               '--------------------------------------------------------------------------------------------------
               
               .TableBorder = tbNone
            Call .FreeLine
               
               .StartTable
                  Call .AddTable("<11|^35|^7|<8|^35|^4;", "", "ผู้จัดทำ|||||;", pcol())
                  Call .TableCell(True, tcFontBold, 1, 1)
               .EndTable
               Call DrawDotUnderLine(mvsp, "<11|^35|^7|<8|^35|^4;", 2)
               
               .StartTable
                  Call .AddTable("<11|^35|^7|<8|^35|^4;", "", "ผู้ตรวจสอบ|||ผู้อนุมัติ||;", pcol())
                  Call .TableCell(True, tcFontBold, 1, 1)
                  Call .TableCell(True, tcFontBold, 1, 4)
               .EndTable
               Call DrawDotUnderLine(mvsp, "<11|^35|^7|<8|^35|^4;", 2)
               Call DrawDotUnderLine(mvsp, "<11|^35|^7|<8|^35|^4;", 5)
               
               
               If mCArray(i + 1, COL.ORG_NAME) <> "" Then .NewPage
   
         Next i
         
         
         
      
      .EndDoc
      
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub


Private Sub mvsp_EndPage()
   'Call PrintFooterGlobal(mvsp, SCREEN_ID)
End Sub

Private Sub mvsp_NewPage()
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
   
   Dim tmpY_BF As Double
   Dim tmpY_AF As Double
   Dim tmpFontSize As Long
   
   With mvsp
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP
      
      HEAD_FORMAT = "<25|^50|>!10|^!15|;"
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!85|^!15|;", 2, 2)
      .StartTable
            Call .AddTable(HEAD_FORMAT, "", "|" & EF_HEADER & "||แบบ EF 8|;", pcol())
            Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 4)
      .EndTable
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!85|^!15|;", 2, 2)
      
      'Call .AddTable("^100|;", "", "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|;", pcol())
      
      strDate = "วันที่พิมพ์ : " & GetServerUserDate(True)
      .StartTable
         'Call .AddTable("^10|^80|>10|;", "", "|" & " ใบสำคัญเงินสดรับ " & "|" & ";", pcol())
         Call .AddTable_MAdj("^25|^50|>25|;", "|" & " ใบสำคัญเงินสดรับ " & "|" & strDate & ";", pcol(), "0|0|1.6|;")

         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
         Call .TableCell(taRightMiddle, tcAlign, 1, 3)
      .EndTable

    '  Call .AddTable("^100|;", "", "วันที่ " & ThaiLongDate(DateDMY2YMD(mParam("FROM_DOC_DATE"))) & " - " & ThaiLongDate(DateDMY2YMD(mParam("TO_DOC_DATE"))) & "|;", pcol())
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




