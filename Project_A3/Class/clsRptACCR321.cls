VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR321"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR321"
Private Const SCREEN_ID = "ACCR321"
Private Const TITLE_NAME = "ทะเบียนคุมเงินทดรองราชการ"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"

Private SUMMARY_FORMAT As String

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
Private mPagePosY As Double
Dim stmp As String

Dim isLastPage As Boolean

Dim Rowcount As Long
Dim tmpi As Long
Dim tmphead As String


Private Enum COL
   DOC_DATE
   doc_no
   Description
   ADV_TOTAL_AMT
   BANK_AMT
   DEBT_AMT
   VOURCHER_AMT
   CASH_AMT
   REF_DOC_NO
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
Dim Rowcount As Long

GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.Init(COL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DOC_DATE", DateDMY2YMD(mParam("FROM_DOC_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DOC_DATE", DateDMY2YMD(mParam("TO_DOC_DATE"))) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR321", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.Description, "DESCRIPTION")
   Call cls.SetValue(COL.ADV_TOTAL_AMT, "ADVANCE_TOTAL_AMT")
   Call cls.SetValue(COL.CASH_AMT, "CASH_AMT")
   Call cls.SetValue(COL.BANK_AMT, "BANK_AMT")
   Call cls.SetValue(COL.DEBT_AMT, "DEBT_AMT")
   Call cls.SetValue(COL.VOURCHER_AMT, "VOUCHER_AMT")
   Call cls.SetValue(COL.REF_DOC_NO, "REF_DOC_NO")
   
    'Output
   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      pData(COL.DOC_DATE) = cls.GetValue(COL.DOC_DATE)
      pData(COL.Description) = cls.GetValue(COL.Description)
      pData(COL.ADV_TOTAL_AMT) = cls.GetValue(COL.ADV_TOTAL_AMT)
      pData(COL.CASH_AMT) = cls.GetValue(COL.CASH_AMT)
      pData(COL.BANK_AMT) = cls.GetValue(COL.BANK_AMT)
      pData(COL.DEBT_AMT) = cls.GetValue(COL.DEBT_AMT)
      pData(COL.VOURCHER_AMT) = cls.GetValue(COL.VOURCHER_AMT)
      pData(COL.REF_DOC_NO) = cls.GetValue(COL.REF_DOC_NO)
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

Private Sub PrintDetail()
   On Error GoTo ErrHandle
   Dim pic As IPictureDisp
   Dim i As Long
   Dim strprint As String
   Dim pcol() As Long
   Dim tmpDate As String
   Dim strDate As String
   Dim oldReqname As String
   Dim oldDate As String
   Dim count As Long
   Dim tmpTotal As String
   Dim tmpCash As String
   Dim tmpBank As String
   Dim tmpDebt As String
   Dim tmpVoucher As String
   Dim startY As Double
   Dim endY As Double

   oldDate = ""

   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "^8|^10|^22|^8|^27|^0|^0|^9|!^12|;"
   COLUMN_FORMAT2 = "^8|^10|^22|^8|^9|^9|^9|^9|!^12|;"
   DETAIL_FORMAT = "^8|<10|<22|>8|>9|>9|>9|>9|!^12|;"
   SUMMARY_FORMAT = "^8|^10|>22|>8|>9|>9|>9|>9|!^12|;"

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
      .TableBorder = tbColumns
      count = 1
      
      strprint = "||" & mCArray(1, COL.Description) & "|" & Format_Money(mCArray(1, _
              COL.ADV_TOTAL_AMT), , , False) & "|" & Format_Money(mCArray(1, COL.BANK_AMT), , , _
              False) & "|" & Format_Money(mCArray(1, COL.DEBT_AMT), , , False) & "|" & _
              Format_Money(mCArray(1, COL.VOURCHER_AMT), , , False) & "|" & Format_Money(mCArray( _
              1, COL.CASH_AMT), , , False) & "||;"
      startY = .currentY
      Call .AddTable_MAdj(SUMMARY_FORMAT, strprint, pcol(), "")
      endY = .currentY
      Call DrawLineVerticalSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, startY, endY)
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 9)
      .penStyle = psSolid
                          
      stmp = mCArray(1, COL.ADV_TOTAL_AMT)
      tmpTotal = str$(val(tmpTotal) + val(stmp))
      stmp = mCArray(1, COL.CASH_AMT)
      tmpCash = str$(val(tmpCash) + val(stmp))
      stmp = mCArray(1, COL.BANK_AMT)
      tmpBank = str$(val(tmpBank) + val(stmp))
      stmp = mCArray(1, COL.DEBT_AMT)
      tmpDebt = str$(val(tmpDebt) + val(stmp))
      stmp = mCArray(1, COL.VOURCHER_AMT)
      tmpVoucher = str$(val(tmpVoucher) + val(stmp))
                           
      For i = 2 To mCArray.ItemCount
         If i <> 2 And oldDate <> mCArray(i, COL.DOC_DATE) Then
            strprint = "||รวม|" & Format_Money(tmpTotal) & "|" & Format_Money(tmpBank) & "|" & _
                    Format_Money(tmpDebt) & "|" & Format_Money(tmpVoucher) & "|" & Format_Money( _
                    tmpCash) & "|" & "||;"
            startY = .currentY
            Call .AddTable_MAdj(SUMMARY_FORMAT, strprint, pcol(), "")
            endY = .currentY
            Call DrawLineVerticalSpecial(mvsp, pcol(), SUMMARY_FORMAT, 1, startY, endY)
            .penStyle = psSolid
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 4, 8)
            .currentY = .currentY - 20
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 4, 8)
            .currentY = .currentY + 20
            .penStyle = psDot
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 3)
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 9, 9)
            .penStyle = psSolid
         End If
      
         stmp = mCArray(i, COL.ADV_TOTAL_AMT)
         tmpTotal = str$(val(tmpTotal) + CDbl(mCArray(i, COL.CASH_AMT)) + CDbl(mCArray(i, _
                 COL.BANK_AMT)) + CDbl(mCArray(i, COL.DEBT_AMT)) + CDbl(mCArray(i, _
                 COL.VOURCHER_AMT)))
         stmp = mCArray(i, COL.CASH_AMT)
         tmpCash = str$(val(tmpCash) + val(stmp))
         stmp = mCArray(i, COL.BANK_AMT)
         tmpBank = str$(val(tmpBank) + val(stmp))
         stmp = mCArray(i, COL.DEBT_AMT)
         tmpDebt = str$(val(tmpDebt) + val(stmp))
         stmp = mCArray(i, COL.VOURCHER_AMT)
         tmpVoucher = str$(val(tmpVoucher) + val(stmp))
                            
         strprint = ThaiShortDate2(mCArray(i, COL.DOC_DATE)) & "|" & mCArray(i, COL.doc_no) & "|" _
                 & mCArray(i, COL.Description) & "|" & "|" & IIf(ToDbl(mCArray(i, COL.BANK_AMT)) _
                 = 0, "", Format_Money(mCArray(i, COL.BANK_AMT))) & "|" & IIf(ToDbl(mCArray(i, _
                 COL.DEBT_AMT)) = 0, "", Format_Money(mCArray(i, COL.DEBT_AMT))) & "|" & IIf( _
                 ToDbl(mCArray(i, COL.VOURCHER_AMT)) = 0, "", Format_Money(mCArray(i, _
                 COL.VOURCHER_AMT))) & "|" & IIf(ToDbl(mCArray(i, COL.CASH_AMT)) = 0, "", _
                 Format_Money(mCArray(i, COL.CASH_AMT))) & "|" & mCArray(i, COL.REF_DOC_NO) & "|;"

         'Call CheckNewPage(mvsp, DETAIL_FORMAT, strprint, -1 * (.MarginTop))
         Call CheckNewPage(mvsp, DETAIL_FORMAT, strprint)
         
         startY = .currentY
         Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "")
         endY = .currentY
         Call DrawLineVerticalSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, startY, endY)
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 9)
         .penStyle = psSolid
         
         If i = mCArray.ItemCount Then
            strprint = "||ยอดยกไป|" & Format_Money(tmpTotal) & "|" & Format_Money(tmpBank) & "|" _
                    & Format_Money(tmpDebt) & "|" & Format_Money(tmpVoucher) & "|" & Format_Money( _
                    tmpCash) & "|" & "||;"
            startY = .currentY
            Call .AddTable_MAdj(SUMMARY_FORMAT, strprint, pcol(), "")
            endY = .currentY
            Call DrawLineVerticalSpecial(mvsp, pcol(), SUMMARY_FORMAT, 1, startY, endY)
            .penStyle = psSolid
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 4, 8)
            .currentY = .currentY - 20
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 4, 8)
            .currentY = .currentY + 20
            .penStyle = psDot
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 3)
            Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 9, 9)
            .penStyle = psSolid
         End If
         oldDate = mCArray(i, COL.DOC_DATE)
      Next i
      
      isLastPage = True
      
      .EndDoc
      
      Call PrintOverlayPageNo(mvsp, 0, mPagePosY)
    
      '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub


Private Sub mvsp_EndPage()
   mvsp.CancelPrintFile = Not isLastPage
'   Call PrintFooterGlobal(mvsp, SCREEN_ID)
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
   Dim startY As Double
   Dim endY As Double

   With mvsp
      If .CurrentPage <> 1 Then
         .CancelPrintFile = True
      End If
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP

      startY = .currentY
      .PenWidth = 3
      Call DrawLineHorizonSpecial(mvsp, pcol(), "^15|^70|^15;", 3, 3)
      Call .AddTable("^15|^70|!^15!|;", "", "|งานเงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|แบบ EF26|;", pcol())
      endY = .currentY
      Call DrawLineHorizonSpecial(mvsp, pcol(), "^15|^70|^15;", 3, 3)
      Call DrawLineVerticalSpecial(mvsp, pcol(), "^15|^70|^15;", 3, startY, endY)
      .PenWidth = 1
      
      mPagePosY = .currentY
      
      strDate = "วันที่พิมพ์ : " & GetServerUserDate(True)
      .StartTable
         'Call .AddTable("^26|^48|>26|;", "", "|ทะเบียนคุมเงินทดรองราชการ" & "||;", pcol())
         Call .AddTable_MAdj("^26|^48|>26|;", "|ทะเบียนคุมเงินทดรองราชการ|" & strDate & "|;", pcol(), "0|0|1.6|;")
         'Call .AddTable_MAdj("^26|^48|>26|;", "||" & strDate & "|;", pcol(), "0|0|1.6|;")

         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
         Call .TableCell(taRightBottom, tcAlign, 1, 3)
      .EndTable

      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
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
   Dim startY As Double
   Dim endY As Double

   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   
   
   startY = mvsp.currentY
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 9)
   strprint = "วัน เดือน ปี|เลขที่เอกสาร|รายการ|เงินรับ|เงินจ่าย|||เงินสดคงเหลือ|หมายเหตุ|"
   Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 5, 7)
   endY = mvsp.currentY
   Call DrawLineVerticalSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, startY, endY)
   
   startY = mvsp.currentY
   strprint = "||||เงินฝากธนาคาร|ลูกหนี้|ใบสำคัญ|||"
   Call mvsp.AddTable(COLUMN_FORMAT2, "", strprint, pcol())
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 9)
   endY = mvsp.currentY
   Call DrawLineVerticalSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, startY, endY)
   
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub






