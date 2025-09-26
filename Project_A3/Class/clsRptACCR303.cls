VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR303"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR303"
Private Const SCREEN_ID = "ACCR303"
Private Const TITLE_NAME = "รายงานสรุปรายการเช็ครายวัน"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"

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

Dim Rowcount As Long
Dim tmpi As Long

Dim isLastPage As Boolean
Private mblnPrintFileHeader As Boolean

Private Enum col
   CHEQUE_NO
   REQ_NO
   PAYEE
   CHEQUE_AMT
   BOOK_BANK_ID
   BOOK_BANK_NO
   BOOK_BANK_NAME
   CHEQUE_STATUS
   CANCEL_REMARK
   count
End Enum

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    mblnPrintFileHeader = True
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

GetData = False
   
   Set mCArray = New CgrdArray
   Call mCArray.Init(col.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
    If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mParam("BOOK_BANK_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_FR", DateDMY2YMD(mParam("CHEQUE_DATE_FR"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_TO", DateDMY2YMD(mParam("CHEQUE_DATE_TO"))) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR303", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
 
    'Check data
    errCode = val(SASDGetValue(gSaSc, rcode, "RET_CODE"))
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RECORD_CNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, col.count, rcode)
   
   Call cls.SetValue(col.BOOK_BANK_NAME, "BOOK_BANK_NAME")
   Call cls.SetValue(col.BOOK_BANK_ID, "BOOK_BANK_ID")
   Call cls.SetValue(col.BOOK_BANK_NO, "BOOK_BANK_NO")
   Call cls.SetValue(col.CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(col.REQ_NO, "REQ_NO")
   Call cls.SetValue(col.PAYEE, "PAYEE")
   Call cls.SetValue(col.CHEQUE_AMT, "CHEQUE_AMT")
   Call cls.SetValue(col.CHEQUE_STATUS, "STATUS")
   Call cls.SetValue(col.CANCEL_REMARK, "CANCEL_REMARK")

    ' Output Data
      For i = 0 To Rowcount - 1
      ReDim pData(col.count) As String
      ReDim pData(0 To col.count) As String
      pData(col.BOOK_BANK_NAME) = cls.GetValue(col.BOOK_BANK_NAME)
      pData(col.BOOK_BANK_ID) = cls.GetValue(col.BOOK_BANK_ID)
      pData(col.BOOK_BANK_NO) = cls.GetValue(col.BOOK_BANK_NO)
      pData(col.CHEQUE_NO) = cls.GetValue(col.CHEQUE_NO)
      pData(col.REQ_NO) = cls.GetValue(col.REQ_NO)
      pData(col.PAYEE) = cls.GetValue(col.PAYEE)
      pData(col.CHEQUE_AMT) = cls.GetValue(col.CHEQUE_AMT)
      pData(col.CHEQUE_STATUS) = cls.GetValue(col.CHEQUE_STATUS)
      pData(col.CANCEL_REMARK) = cls.GetValue(col.CANCEL_REMARK)
      mCArray.Add pData
   Next i
      

tmpi = 1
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
   Dim count As Long
   Dim CheckRow As Long
   Dim i As Long
   Dim CHEQUE_AMT_Sum As Double
   Dim strprint As String
   Dim pcol() As Long
   Dim tmpDate As String
   Dim strDate As String
   Dim tmpbbId As String
   Dim sExpCol As String
   
   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "^!10|^!10|^!33|^!20|^!7|^!20;"
   DETAIL_FORMAT = "^!10|^!10|<!33|>!20|^!7|<!20;"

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
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
     
      For i = 1 To mCArray.ItemCount
         If tmpbbId <> mCArray(i, col.BOOK_BANK_ID) Then
            If i > 1 Then
               
               Call .AddExportCol(sExpCol & "|")
               Call .AddTable("^0|^0|>53|>20|^7|^20|;", "", "||รวม " & count & " ฉบับ |" & Format_Money( _
                       CStr(CHEQUE_AMT_Sum)) & "|||;", pcol())
                       
               count = 0
               CHEQUE_AMT_Sum = 0
               tmpi = i
               sExpCol = ""
               mblnPrintFileHeader = True
               .NewPage
            End If
         End If

         mblnPrintFileHeader = False

         strprint = mCArray(i, col.CHEQUE_NO) & "|" & mCArray(i, col.REQ_NO) & "|" & mCArray(i, _
                 col.PAYEE) & "|" & Format_Money(mCArray(i, col.CHEQUE_AMT)) & "|" & mCArray(i, _
                 col.CHEQUE_STATUS) & "|" & mCArray(i, col.CANCEL_REMARK) & "|;"
         
         sExpCol = mCArray(i, col.BOOK_BANK_NO)
         Call .AddExportCol(sExpCol & "|")
         Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "")
        
         If mCArray(i, col.CHEQUE_STATUS) = "" Then
            CHEQUE_AMT_Sum = CHEQUE_AMT_Sum + mCArray(i, col.CHEQUE_AMT)
            count = count + 1
         End If

         CheckRow = CheckRow + 1

         tmpbbId = mCArray(i, col.BOOK_BANK_ID)
      Next i
      
      Call .AddExportCol(sExpCol & "|")
      Call .AddTable("^0|^0|>53|>20|^7|^20|;", "", "||รวม " & count & " ฉบับ |" & Format_Money(CStr( _
              CHEQUE_AMT_Sum)) & "|||;", pcol())
      
      .EndDoc
      
      Call PrintOverlayPageNo(mvsp)
      
      '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub


Private Sub mvsp_EndPage()
   If Not mblnPrintFileHeader Then mvsp.CancelPrintFile = Not isLastPage
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
   If mblnPrintFileHeader Then mvsp.FreeLine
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
   
   With mvsp
      If .CurrentPage <> 1 Then
'         .CancelPrintFile = True
      End If
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP

      Call .AddTable("^100|;", "", "รายงานสรุปรายการเช็คธนาคารกรุงไทย|;", pcol())
      
      .StartTable
      'Call .AddTable("^25|^50|>25|;", "", "| " & mCArray(tmpi, col.BOOK_BANK_NAME) & " " & Format_BookBankNo(mCArray(tmpi, col.BOOK_BANK_NO)) & "|วันที่พิมพ์" & GetServerUserDate(True) & ";", pcol())
         
      Call .AddTable_MAdj("^17|^65|>18|;", "|" & mCArray(tmpi, col.BOOK_BANK_NAME) & _
              "|วันที่พิมพ์ : " & GetServerUserDate(True) & ";", pcol(), "0|0.95|1.5")
      If Len(mCArray(tmpi, col.BOOK_BANK_NO)) <> 0 Then
         Call .AddTable("^17|^65|>18|;", "", "|" & Format_BookBankNo(mCArray(tmpi, _
                 col.BOOK_BANK_NO)) & "|;", pcol)
      End If
      Call .TableCell(False, tcFontBold, 1, 3)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
     
      If mParam("CHEQUE_DATE_TO") <> mParam("CHEQUE_DATE_FR") Then
         Call .AddTable("^100|;", "", "วันที่ " & ThaiLongDate(DateDMY2YMD(mParam( _
                 "CHEQUE_DATE_FR"))) & " -  " & ThaiLongDate(DateDMY2YMD(mParam( _
                 "CHEQUE_DATE_TO"))) & "|;", pcol())
      Else
         Call .AddTable("^100|;", "", "วันที่ " & ThaiLongDate(DateDMY2YMD(mParam( _
                 "CHEQUE_DATE_FR"))) & "|;", pcol())
      End If
     
      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
'      strDate = "เงื่อนไข :  "
'
'      If mParam("BOOK_BANK_NAME") <> "" Then strDate = strDate & " " & mParam("BOOK_BANK_NAME")
      
      strDate = strDate & "|;"
      
      Call .AddTable("<100|;", "", strDate, pcol())
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
      .CancelPrintFile = False
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_NewPage", gErrhandler.LastErrMsg
End Sub

   Private Sub PrintHeader()
On Error GoTo ErrHandle


Dim pcol() As Long
Dim tbdTemp As TableBorderSettings
Dim strprint  As String
Dim sTableHead As String

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   
   strprint = "เลขที่เช็ค|เลขที่ฎีกา|สั่งจ่าย|จำนวนเงิน|สถานะ|หมายเหตุ"
   Call mvsp.AddExportCol("เลขที่บัญชี|")
   Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub



   






