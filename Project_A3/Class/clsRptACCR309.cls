VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR309"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements clsReport

Private Const MODULE_NAME = "clsRptACCR309"
Private Const SCREEN_ID = "ACCR309"
Private Const TITLE_NAME = "ใบสั่งจ่ายเช็ค (EF1)"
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
Dim tmpArray As CgrdArray


Private Enum COL
   JOURNAL_ID
   JOURNAL_NO
   CHEQUE_ID
   ORG_NAME
   ORG_FULLCODE
   CHEQUE_DATE
   CHEQUE_NO
   PAYEE
   CHEQUE_AMT
   REQ_PER_ID
   REQ_NO
   doc_no
   EXP_NAME
   CREATE_NAME
   JOURNAL_DESCRIPTION
   BOOK_BANK_NAME
   count
End Enum

Private Enum COL_DETAIL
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
Dim Rowcount As Long
Dim rowcount2 As Long
Dim stmp As String
GetData = False

   Set tmpArray = New CgrdArray
   Set mCArray_Detail = New CgrdArray
   Set mCArray = New CgrdArray
   Set mCollection = New Collection
   
   Call mCArray.Init(COL.count)
   Call mCArray_Detail.Init(COL_DETAIL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DATE", DateDMY2YMD(mParam("FROM_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DATE", DateDMY2YMD(mParam("TO_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_CHEQUE_NO", mParam("FROM_CHEQUE_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_CHEQUE_NO", mParam("TO_CHEQUE_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_TYPE", mParam("BOOK_BANK_TYPE")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A3_RptACCR309", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
    'Check data
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RECORD_CNT"))
   Call cls.Init(gSaSc, RowPipe, Rowcount, COL.count, rcode)
   
   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      Call cls.SetValue(i, "RECORD")
   
      pData(COL.JOURNAL_ID) = cls.GetValue(i)
      pData(COL.JOURNAL_NO) = cls.GetValue(i)
      pData(COL.CHEQUE_ID) = cls.GetValue(i)
      pData(COL.ORG_NAME) = cls.GetValue(i)
      pData(COL.ORG_FULLCODE) = cls.GetValue(i)
      pData(COL.CHEQUE_DATE) = cls.GetValue(i)
      pData(COL.CHEQUE_NO) = cls.GetValue(i)
      pData(COL.PAYEE) = cls.GetValue(i)
      pData(COL.CHEQUE_AMT) = cls.GetValue(i)
      pData(COL.REQ_PER_ID) = cls.GetValue(i)
      pData(COL.REQ_NO) = cls.GetValue(i)
      pData(COL.CREATE_NAME) = cls.GetValue(i)
      pData(COL.EXP_NAME) = cls.GetValue(i)
      pData(COL.doc_no) = cls.GetValue(i)
      pData(COL.JOURNAL_DESCRIPTION) = cls.GetValue(i)
      pData(COL.BOOK_BANK_NAME) = cls.GetValue(i)
'      rowcount2 = val(SASDGetValue(gSaSc, rcode, "DOC_ROW_COUNT[" & i & "]"))
'      Call cls2.Init(gSaSc, RowPipe, rowcount2, 1, rcode)
'      sTmpStr = ""
'      For j = 0 To rowcount2 - 1
'        Call cls2.SetValue(j, "DOC_NO[" & j & "]")
'        If sTmpStr <> "" Then sTmpStr = sTmpStr & " , "
'        sTmpStr = sTmpStr & cls2.GetValue(j)
'      Next j
'      pData(COL.doc_no) = sTmpStr
'
'
'      rowcount2 = val(SASDGetValue(gSaSc, rcode, "EXP_NAME_ROW_COUNT[" & i & "]"))
'      Call cls2.Init(gSaSc, RowPipe, rowcount2, 1, rcode)
'      sTmpStr = ""
'      For j = 0 To rowcount2 - 1
'        Call cls2.SetValue(j, "EXP_NAME[" & j & "]")
'        If sTmpStr <> "" Then sTmpStr = sTmpStr & " , "
'        sTmpStr = sTmpStr & cls2.GetValue(j)
'      Next j
'      pData(COL.EXP_NAME) = sTmpStr
      mCArray.Add pData
       
      ReDim pData(COL_DETAIL.count) As String
      ReDim pData(0 To COL_DETAIL.count) As String
        rowcount2 = val(SASDGetValue(gSaSc, rcode, "ACC_CODE_ROW_COUNT[" & i & "]"))
      Call cls2.Init(gSaSc, RowPipe, rowcount2, 1, rcode)
      mCArray_Detail.Clear
      
      For j = 0 To rowcount2 - 1
        Call cls2.SetValue(j, "ACC_CODE[" & i & "]")
           pData(COL_DETAIL.acc_code) = cls2.GetValue(j)
           pData(COL_DETAIL.DR_AMT) = cls2.GetValue(j)
           mCArray_Detail.Add pData
           ReDim pData(COL_DETAIL.count) As String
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
Dim strPrint As String
Dim pCol() As Long
Dim tmpDate As String
Dim strDate As String
Dim oldReqname As String
Dim count As Long
Dim strFormat As String
Dim expName As String

Dim tmpCurrY As Double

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
      .AutoRTF = False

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
               
            strFormat = "<10|^40|15|^35|;"
            Call .AddTable(strFormat, "", "หน่วยงาน |" & mCArray(i, COL.ORG_NAME) & "|" & " รหัสหน่วยงาน |" & Format_Org(mCArray(i, COL.ORG_FULLCODE)) & "|;", pCol())
            Call DrawDotUnderLine(mvsp, strFormat, 2)
            Call DrawDotUnderLine(mvsp, strFormat, 4)
            Call .AddTable("<10|^40|15|^35|;", "", "วัน เดือน ปี  |" & ThaiLongDate(mCArray(i, COL.CHEQUE_DATE)) & "|" & " เลขที่เช็ค |" & mCArray(i, COL.CHEQUE_NO) & "|;", pCol())
            Call DrawDotUnderLine(mvsp, "<10|^40|15|^35|;", 2)
            Call DrawDotUnderLine(mvsp, "<10|^40|15|^35|;", 4)
            Call .AddTable("<8|<92|;", "", "จ่ายให้ |" & mCArray(i, COL.PAYEE) & "|;", pCol())
            Call DrawDotUnderLine(mvsp, "<8|<92|;", 2)
            Call .AddTable("<10|<90|;", "", "จำนวนเงิน |" & Format_Money2(mCArray(i, COL.CHEQUE_AMT)) & "|;", pCol())
            Call DrawDotUnderLine(mvsp, "<10|<90|;", 2)
            Call .AddTable("<17|^32|10|^40|;", "", "เลขใบสำคัญเจ้าหนี้ |" & mCArray(i, COL.doc_no) & "|" & " เลขที่ฎีกา |" & mCArray(i, COL.REQ_NO) & "|;", pCol())
            Call DrawDotUnderLine(mvsp, "<17|^32|10|^40|;", 2)
            Call DrawDotUnderLine(mvsp, "<17|^32|10|^40|;", 4)
            Call .AddTable("<12|<88|;", "", "บัญชีธนาคาร |" & mCArray(i, COL.BOOK_BANK_NAME) & "|;", pCol())
            Call DrawDotUnderLine(mvsp, "<12|<88|;", 2)

            tmpCurrY = .currentY
            
            expName = mCArray(i, COL.EXP_NAME)
            If expName <> "" Then
               Call .AddTable("<10|<90|;", "", "รายละเอียด|" & expName & "|;", pCol())
            Else
               Call .AddTable_MAdj("<10|<90|;", "รายละเอียด|" & mCArray(i, COL.JOURNAL_DESCRIPTION) & "|;", pCol(), "|0.90|")
            End If
            
            .currentY = tmpCurrY
            
            .FreeLine
            Call DrawDotUnderLine(mvsp, "<10|<90|;", 2)
            Call .AddTable("<10|<90|;", "", "||;", pCol())
            Call DrawDotUnderLine(mvsp, "<10|<90|;", 2)
            Call .AddTable("<10|<90|;", "", "||;", pCol())
            Call DrawDotUnderLine(mvsp, "<10|<90|;", 2)
            Call .AddTable("<10|<90|;", "", "||;", pCol())
            Call DrawDotUnderLine(mvsp, "<10|<90|;", 2)
            Call .AddTable("<10|<90|;", "", "||;", pCol())
            Call DrawDotUnderLine(mvsp, "<10|<90|;", 2)

                
                
              '-----------------------------------------------------------------------------------------
                        
            Call .FreeLine
            
            Call .AddTable("^100|;", "", "รายละเอียดผังบัญชี|;", pCol())
            
            Call DrawLineHorizonSpecial(mvsp, pCol(), "!25|^!50|25|;", 2, 2)
            Call .AddTable("!25|^!50|25|;", "", "|ระบบธุรกิจ||;", pCol())
            Call DrawLineHorizonSpecial(mvsp, pCol(), "!25|^!50|25|;", 2, 2)
            Call .AddTable("!25|!^25|!^25|25|;", "", "|เลขที่บัญชี|บาท||;", pCol())
            Call DrawLineHorizonSpecial(mvsp, pCol(), "!25|^!50|25|;", 2, 2)
            
            Set mCArray_Detail = mCollection(i)
            For j = 1 To mCArray_Detail.ItemCount
               Call .AddTable("!25|!^25|!>25|25|;", "", "|" & mCArray_Detail(j, COL_DETAIL.acc_code) & "|" & Format_Money(mCArray_Detail(j, COL_DETAIL.DR_AMT), , , False) & "||;", pCol())
               Call DrawLineHorizonSpecial(mvsp, pCol(), "!25|^!50|25|;", 2, 2)
            Next j
             
             
            If j <> 6 Then
               For j = mCArray_Detail.ItemCount + 1 To 6
               Call .AddTable("!25|!^25|!>25|25|;", "", "|" & "|" & "||;", pCol())
               Call DrawLineHorizonSpecial(mvsp, pCol(), "!25|^!50|25|;", 2, 2)
               Next j
            End If
             
             
            Call .FreeLine
            Call .FreeLine
            '-----------------------------------------------------------------------------------------
            
            Call .AddTable("<10|^40|10|^40|;", "", "ผู้จัดทำ |" & mCArray(i, COL.CREATE_NAME) & "||;", pCol())
            Call DrawDotUnderLine(mvsp, "<10|^40|10|^40|;", 2, 50)
            
            Call .AddTable("<10|^40|^8|^42|;", "", "ผู้ตรวจสอบ |" & "|ผู้อนุมัติ||;", pCol())
            Call DrawDotUnderLine(mvsp, "<10|^40|8|^42|;", 2, 50)
            Call DrawDotUnderLine(mvsp, "<10|^40|8|^42|;", 4, 50)
            
            If i <> mCArray.ItemCount Then .NewPage
    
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
   Dim pCol() As Long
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
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP
      Call .FreeLine
      Call DrawLineHorizonSpecial(mvsp, pCol(), "!85|^!15|;", 2, 2)
      Call .AddTable("!85|^!15|;", "", "|แบบ EF1|;", pCol())
      Call DrawLineHorizonSpecial(mvsp, pCol(), "!85|^!15|;", 2, 2)

      'Call .AddTable("^100|;", "", "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|;", pcol())
      
      tmpY_BF = .currentY
      Call .AddTable("^100|;", "", "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|;", pCol())
      
      tmpY_AF = .currentY
      tmpFontSize = .FontSize
      
      .FontSize = 12
      .currentY = tmpY_BF + 50
      
      Call .AddTable("^80|>20|;", "", "|" & mCArray(.CurrentPage, COL.JOURNAL_NO) & "|;", pCol())
      
      .FontSize = tmpFontSize
      .currentY = tmpY_AF
      
      strDate = "วันที่พิมพ์ : " & GetServerUserDate(True)
      .StartTable
         'Call .AddTable("^25|^50|>25|;", "", "|" & " ใบสั่งจ่ายเช็ค " & "|" & strDate & ";", pcol())
         Call .AddTable_MAdj("^25|^50|>25|;", "|" & " ใบสั่งจ่ายเช็ค " & "|" & strDate & ";", pCol(), "0|0|1.6|;")

         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
         Call .TableCell(taRightMiddle, tcAlign, 1, 3)
      .EndTable

      Call .FreeLine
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

