VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR310"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR310"
Private Const SCREEN_ID = "ACCR310"
Private Const TITLE_NAME = "รายงานรายละเอียดการรับจ่ายเงินประจำวัน"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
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
Private m_LWidth As String


Dim sBalance As String
Dim stmp As String
Dim Rowcount As Long
Dim tmpi As Long
Dim tmphead As String

Dim isLastPage As Boolean

Private Enum COL
JOURNAL_DATE
JOURNAL_NO
REF_DOC_NO
REF_EF8_NAME
REF_EF8_AMT
REF_EF6_NAME
REF_EF6_AMT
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
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DATE", DateDMY2YMD(mParam("FROM_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DATE", DateDMY2YMD(mParam("TO_DATE"))) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR310", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
          'Check data
         If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
         Rowcount = val(SASDGetValue(gSaSc, rcode, "RECORD_CNT"))
         Set cls = New clsPipeData
         Call cls.Init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode)
         Call cls.SetValue(COL.JOURNAL_DATE, "JOURNAL_DATE")
         Call cls.SetValue(COL.JOURNAL_NO, "JOURNAL_NO")
         Call cls.SetValue(COL.REF_DOC_NO, "REF_DOC_NO")
         Call cls.SetValue(COL.REF_EF8_NAME, "REF_EF8_NAME")
         Call cls.SetValue(COL.REF_EF8_AMT, "REF_EF8_AMT")
         Call cls.SetValue(COL.REF_EF6_NAME, "REF_EF6_NAME")
         Call cls.SetValue(COL.REF_EF6_AMT, "REF_EF6_AMT")

   sBalance = GetDataSinglePipe(SASDGetValue(gSaSc, rcode, "BALANCE"))

      'Output
         For i = 0 To Rowcount - 1
            ReDim pData(COL.count) As String
            ReDim pData(0 To COL.count) As String
            pData(COL.JOURNAL_DATE) = cls.GetValue(COL.JOURNAL_DATE)
            pData(COL.JOURNAL_NO) = cls.GetValue(COL.JOURNAL_NO)
            pData(COL.REF_DOC_NO) = cls.GetValue(COL.REF_DOC_NO)
            pData(COL.REF_EF8_NAME) = cls.GetValue(COL.REF_EF8_NAME)
            pData(COL.REF_EF8_AMT) = cls.GetValue(COL.REF_EF8_AMT)
            pData(COL.REF_EF6_NAME) = cls.GetValue(COL.REF_EF6_NAME)
            pData(COL.REF_EF6_AMT) = cls.GetValue(COL.REF_EF6_AMT)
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
   Dim count As Long
   
   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "^7|^10|^9|^16|^7|^16|^7|^11|^!7;"
   COLUMN_FORMAT2 = "^7|^10|^9|^23|^0|^23|^0|^11|^!7;"
   DETAIL_FORMAT = "^7|^10|<9|<16|>7|<16|>7|>11|<!7;"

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
      count = 1
         
      strprint = "|||||ยอดยกมา||" & Format_Money(sBalance) & "|;"
      Call .AddTable_MAdj("^0|^0|^0|^0|^0|>72|>0|>11|^!7;", strprint, pcol(), "")
                           
      For i = 1 To mCArray.ItemCount
                           
         stmp = mCArray(i, COL.REF_EF8_AMT)
         sBalance = str$(val(sBalance) + val(stmp))
         stmp = mCArray(i, COL.REF_EF6_AMT)
         sBalance = str$(val(sBalance) - val(stmp))
                    
         strprint = ThaiShortDate(mCArray(i, COL.JOURNAL_DATE)) & "|" & mCArray(i, _
                 COL.JOURNAL_NO) & "|" & mCArray(i, COL.REF_DOC_NO) & "|" & mCArray(i, _
                 COL.REF_EF8_NAME) & "|" & Format_Money(mCArray(i, COL.REF_EF8_AMT)) & "|" & _
                 mCArray(i, COL.REF_EF6_NAME) & "|" & Format_Money(mCArray(i, COL.REF_EF6_AMT)) & _
                 "|" & Format_Money(sBalance) & "||;"
         
         Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "0|0|0|0.9|0|0.9|0|0|0.9")
      Next i

      isLastPage = True
         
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
   mvsp.CancelPrintFile = Not isLastPage
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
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
         .CancelPrintFile = True
      End If
   
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP


      Call .AddTable("^100|;", "", "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|;", pcol())
      
      .StartTable
         Call .AddTable("^26|^48|>26|;", "", "|รายงานรายละเอียดการรับจ่ายเงินประจำวัน" & "|วันที่พิมพ์ : " & GetServerUserDate(True) & ";", pcol())

         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable

      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      Call .AddTable("<100|;", "", "เงื่อนไข :  วันที่ " & mParam("FROM_DATE") & IIf(mParam("FROM_DATE") = mParam("TO_DATE"), "", " ถึง " & mParam("TO_DATE")) & ", ปีงบประมาณ " & mParam("BUDGET_YEAR") & "|;", pcol())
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
Dim startY As Double

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
      
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   
   startY = mvsp.currentY
   
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT2, 1, 9)
   strprint = "วัน เดือน ปี|เลขที่เอกสาร|อ้างอิง|รับ (EF 8)||จ่าย (EF 6)||ยอดคงเหลือ|หมายเหตุ"
   Call mvsp.AddTable(COLUMN_FORMAT2, "", strprint, pcol())
   
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 4, 7)
   strprint = "|||รับจาก|จำนวนเงิน|จ่ายให้|จำนวนเงิน||"
   Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
   
   Call DrawLineVerticalSpecial(mvsp, pcol(), COLUMN_FORMAT2, 1, startY, mvsp.currentY)
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub



