VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCF303"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCF303"
Private Const SCREEN_ID = "ACCF303"
Private Const TITLE_NAME = "ใบรับใบสำคัญ"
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
Dim rowCount As Long
Dim tmpi As Long
Dim tmphead As String
Dim sTmpStr As String
Dim mPrintCopyOnly As String


Private Enum COL
   RV_NO
   ORG_NAME
   RV_DATE
   OFFICER_NAME
   POS_NAME
   OFFICER_ORG
   OFFICER_PRV
   doc_no
   doc_date
   APPROVE_AMT
   RECEIVE_NAME
   RV_AMT
   RECEIVE_POS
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
   mPrintCopyOnly = mParam("PRINT_COPY_ONLY")
   Call ProcessReport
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
Dim rowCount As Long
Dim rowcount2 As Long
Dim tmpArray As CgrdArray
GetData = False
   
   Set mCArray_Detail = New CgrdArray
   Set mCArray = New CgrdArray
   Set mCollection = New Collection
   
   Set tmpArray = New CgrdArray
   Call mCArray.Init(COL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RV_ID", mParam("RV_ID")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCF303", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   rowCount = val(SASDGetValue(gSaSc, rcode, "RECORD_CNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.RV_NO, "RV_NO")
   Call cls.SetValue(COL.ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.RV_DATE, "RV_DATE")
   Call cls.SetValue(COL.OFFICER_NAME, "OFFICER_NAME")
   Call cls.SetValue(COL.POS_NAME, "POS_NAME")
   Call cls.SetValue(COL.OFFICER_ORG, "OFFICER_ORG")
   Call cls.SetValue(COL.OFFICER_PRV, "OFFICER_PRV")
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.doc_date, "DOC_DATE")
   Call cls.SetValue(COL.APPROVE_AMT, "APPROVE_AMT")
   Call cls.SetValue(COL.RECEIVE_NAME, "RECEIVE_NAME")
   Call cls.SetValue(COL.RV_AMT, "RV_AMT")
   Call cls.SetValue(COL.RECEIVE_POS, "RECEIVE_POS")
   

   'Output

   For i = 0 To rowCount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.RV_NO) = cls.GetValue(COL.RV_NO)
      pData(COL.ORG_NAME) = cls.GetValue(COL.ORG_NAME)
      pData(COL.RV_DATE) = cls.GetValue(COL.RV_DATE)
      pData(COL.OFFICER_NAME) = cls.GetValue(COL.OFFICER_NAME)
      pData(COL.POS_NAME) = cls.GetValue(COL.POS_NAME)
      pData(COL.OFFICER_ORG) = cls.GetValue(COL.OFFICER_ORG)
      pData(COL.OFFICER_PRV) = cls.GetValue(COL.OFFICER_PRV)
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      pData(COL.doc_date) = cls.GetValue(COL.doc_date)
      pData(COL.APPROVE_AMT) = cls.GetValue(COL.APPROVE_AMT)
      pData(COL.RECEIVE_NAME) = cls.GetValue(COL.RECEIVE_NAME)
      pData(COL.RECEIVE_POS) = cls.GetValue(COL.RECEIVE_POS)
      pData(COL.RV_AMT) = cls.GetValue(COL.RV_AMT)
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

Private Sub ProcessReport()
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
            
            If i > 1 Then
               .NewPage
            End If
            If Len(mPrintCopyOnly) = 0 Then
               Call PrintDetail(i, False)
               .NewPage
            End If
            Call PrintDetail(i, True)

         Next i
         
         
         
      
      .EndDoc
 'Call PrintOverlayPageNo(mvsp)
      
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail(ByVal i As Integer, ByVal pPrintCopy As Boolean)
On Error GoTo ErrHandle
Dim pcol() As Long
Dim strFormat As String


     With mvsp

      .FontBold = True

      .FreeLine
      Call .AddTable("^100|;", "", "งานเงินทุนหมุนเวียน|;", pcol())
      If pPrintCopy Then
         Call .AddTable("^100|;", "", "สำเนา|;", pcol())
      Else
         .FreeLine
      End If
      
      .StartTable
         Call .AddTable("^30|^40|>30|;", "", "|ใบรับใบสำคัญ" & "|เลขที่  " & mCArray(1, COL.RV_NO) & ";", pcol())
         
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable

      .FreeLine

      .FontBold = False
      .TableBorder = tbNone
      strFormat = "50|<11|^39|;"
      Call .AddTable(strFormat, "", "|ส่วนราชการ |" & mCArray(i, COL.ORG_NAME) & "|;", pcol())
      Call DrawDotUnderLine(mvsp, strFormat, 3)
      
      
      Call .AddTable("30|5|5|<10|20|5|10|15|;", "", "|วันที่ |" & val(Mid(mCArray(i, COL.RV_DATE), 9, 10)) & "|เดือน|" & LongMonthTH(val(Mid(mCArray(i, COL.RV_DATE), 6, 7))) & "|พ.ศ.|" & val(Mid(mCArray(i, COL.RV_DATE), 1, 4)) + 543 & "||;", pcol())
      Call DrawDotUnderLine(mvsp, "30|5|5|10|20|5|10|15|;", 3)
      Call DrawDotUnderLine(mvsp, "30|5|5|5|25|5|10|15|;", 5)
      Call DrawDotUnderLine(mvsp, "30|5|5|5|25|5|10|15|;", 7)
      
      .FreeLine
      strFormat = "<15|<85|;"
      Call .AddTable(strFormat, "", "ได้รับใบสำคัญจาก |" & mCArray(i, COL.OFFICER_NAME) & "|;", pcol())
      Call DrawDotUnderLine(mvsp, "<15|^85|;", 2)
      Call .AddTable(strFormat, "", "ตำแหน่ง |" & mCArray(i, COL.POS_NAME) & "|;", pcol())
      Call DrawDotUnderLine(mvsp, "<15|^85|;", 2)
      Call .AddTable("<10|^60|10|^20|;", "", "สังกัด|" & mCArray(i, COL.OFFICER_ORG) & "|" & " จังหวัด |" & mCArray(i, COL.OFFICER_PRV) & "|;", pcol())
      Call DrawDotUnderLine(mvsp, "<10|^60|10|^20|;", 2)
      Call DrawDotUnderLine(mvsp, "<10|^60|10|^20|;", 4)
      Call .AddTable("<25|^45|10|^20|;", "", "เพื่อส่งให้ยืมตามสัญญาเลขที่|" & mCArray(i, COL.doc_no) & "|" & " ลงวันที่ |" & ThaiShortDate(mCArray(i, COL.doc_date)) & "|;", pcol())
      Call DrawDotUnderLine(mvsp, "<25|^45|10|^20|;", 2)
      Call DrawDotUnderLine(mvsp, "<25|^45|10|^20|;", 4)
      
      .StartTable
      'Call .AddTable("<10|^30|<20|^40|;", "", "เป็นเงิน|" & Format_Number(mCArray(i, COL.APPROVE_AMT)) & "|" & "บาท|" & "- " & ConvertNumtoString(mCArray(i, COL.APPROVE_AMT)) & "บาทถ้วน -" & "|;", pcol())
         Call .AddTable_MAdj("<10|^20|<10|^60|;", "เป็นเงิน|" & Format_Number(mCArray(i, COL.APPROVE_AMT)) & "|" & "บาท|" & "- " & ConvertNumtoString(mCArray(i, COL.APPROVE_AMT)) & "บาทถ้วน -" & "|;", pcol, "")
         Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 4, 1, 4)
      .EndTable
      Call DrawDotUnderLine(mvsp, "<10|^20|10|^60|;", 2)
      
      strFormat = "<20|<80|;"
      Call .AddTable(strFormat, "", "ไว้เป็นการถูกต้องแล้ว |" & "|;", pcol())
      
      
      .FreeLine
      .FreeLine
      .FreeLine
      Call .AddTable("<50|<8|^34|^8|;", "", "|ลงชื่อ|" & "  |ผู้รับ|;", pcol())
      Call DrawDotUnderLine(mvsp, "<50|<8|^34|<8|;", 3)
      Call .AddTable("<50|>8|^34|<8|;", "", "|(|" & mCArray(i, COL.RECEIVE_NAME) & "|)|;", pcol())
      Call DrawDotUnderLine(mvsp, "<50|<8|^34|<8|;", 3)
      Call .AddTable("<50|<8|^34|^8|;", "", "|ตำแหน่ง|" & mCArray(i, COL.RECEIVE_POS) & "||;", pcol())
      Call DrawDotUnderLine(mvsp, "<50|<8|^34|<8|;", 3)
               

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
'On Error GoTo ErrHandle
'   Dim TextAlign As TextAlignSettings
'   Dim blnFItalic As Boolean
'   Dim blnFUnderLine As Boolean
'   Dim blnFBold As Boolean
'   Dim intFSize As Integer
'   Dim tblBorder As TableBorderSettings
'   Dim strBudget As String
'   Dim strDate As String
'   Dim pcol() As Long
'   Dim strFormat As String
'
'   With mvsp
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
'
'
'
'    '  Call .AddTable("^100|;", "", "วันที่ " & ThaiLongDate(DateDMY2YMD(mParam("FROM_DOC_DATE"))) & " - " & ThaiLongDate(DateDMY2YMD(mParam("TO_DOC_DATE"))) & "|;", pcol())
'      Call .FreeLine
'
'
'      .TableBorder = tblBorder
'      .FontSize = intFSize
'      .FontBold = blnFBold
'   End With
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "mvsp_NewPage")
'   Err.Raise gErrhandler.LastErrNo, "mvsp_NewPage", gErrhandler.LastErrMsg
End Sub





