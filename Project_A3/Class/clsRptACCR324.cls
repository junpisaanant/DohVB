VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR324"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR324"
Private Const SCREEN_ID = "ACCR324"
Private Const TITLE_NAME = "ทะเบียนคุมหลักฐานการขอเบิก ปีงบประมาณ"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String

Private mCArray_Data As CgrdArray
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
Dim stmp As String
Dim tmpArray As CgrdArray

Dim strThaiDate As String

Dim isLastPage As Boolean

Dim tmpi As Long
Dim tmphead As String
Dim iHeader As Integer

Private Enum COL_DATA
   C_REQ_NAME = 0
   C_MONEY_CODE
   C_REQ_AMT
   C_RESERVE_DATE
   C_DOC_NO
   C_REQ_DATE
   C_LOADED_DATE
   c_req_no
   C_REMARK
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
   Set mCArray_Data = Nothing
   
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
Dim cls As clsPipeData
Dim Rowcount As Long

GetData = False
   
   Set mCArray_Data = New CgrdArray

   Call mCArray_Data.Init(COL_DATA.C_COUNT)
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_REQ_DATE", DateDMY2YMD(mParam("FROM_REQ_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_REQ_DATE", DateDMY2YMD(mParam("TO_REQ_DATE"))) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR324", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
  
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Call cls.Init(gSaSc, ColumnPipe, Rowcount, COL_DATA.C_COUNT, rcode)

   ReDim pData(0 To COL_DATA.C_COUNT) As String
   For i = 0 To Rowcount - 1
      Call cls.SetValue(COL_DATA.C_REQ_NAME, "REQ_NAME")
      Call cls.SetValue(COL_DATA.C_MONEY_CODE, "MONEY_CODE")
      Call cls.SetValue(COL_DATA.C_REQ_AMT, "REQ_AMT")
      Call cls.SetValue(COL_DATA.C_RESERVE_DATE, "RESERVE_DATE")
      Call cls.SetValue(COL_DATA.C_DOC_NO, "DOC_NO")
      Call cls.SetValue(COL_DATA.C_REQ_DATE, "REQ_DATE")
      Call cls.SetValue(COL_DATA.C_LOADED_DATE, "LOADED_DATE")
      Call cls.SetValue(COL_DATA.c_req_no, "REQ_NO")
      Call cls.SetValue(COL_DATA.C_REMARK, "REMARK")

      pData(COL_DATA.C_REQ_NAME) = cls.GetValue(COL_DATA.C_REQ_NAME)
      pData(COL_DATA.C_MONEY_CODE) = cls.GetValue(COL_DATA.C_MONEY_CODE)
      pData(COL_DATA.C_REQ_AMT) = cls.GetValue(COL_DATA.C_REQ_AMT)
      pData(COL_DATA.C_RESERVE_DATE) = cls.GetValue(COL_DATA.C_RESERVE_DATE)
      pData(COL_DATA.C_DOC_NO) = cls.GetValue(COL_DATA.C_DOC_NO)
      pData(COL_DATA.C_REQ_DATE) = cls.GetValue(COL_DATA.C_REQ_DATE)
      pData(COL_DATA.C_LOADED_DATE) = cls.GetValue(COL_DATA.C_LOADED_DATE)
      pData(COL_DATA.c_req_no) = cls.GetValue(COL_DATA.c_req_no)
      pData(COL_DATA.C_REMARK) = cls.GetValue(COL_DATA.C_REMARK)

      mCArray_Data.Add pData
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

Dim i As Long
Dim strprint As String
Dim pcol() As Long
Dim COLUMN_ADJUST As String

      C_HEAD_FILE_FORMAT = "^100|;"
      COLUMN_FORMAT = "^17|^6|^10|^9|^8|^12|^8|^8|^8|^!14;"
      COLUMN_FORMAT2 = "^17|^6|^10|^9|^8|^12|^24|^0|^0|^!14;"
      DETAIL_FORMAT = "<17|^6|>10|^9|^8|<12|^8|^8|^8|<14;"
      COLUMN_ADJUST = "0.9|0|0|0|0|0.9|0|0|0|0"

     With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
      iHeader = 1
      
'/////////////////////////////////StartDoc//////////////////////////////////////
     .StartDoc (True)
        
       .FontName = G_FONTNAMEDETAIL
       .FontSize = G_FONTSIZEDETAIL
       .FontBold = G_FONTBOLDDETAIL
       .TableBorder = tbAll
        
        For i = 1 To mCArray_Data.ItemCount
      
          strprint = ""
          strprint = strprint & mCArray_Data(i, COL_DATA.C_REQ_NAME) & "|"
          strprint = strprint & mCArray_Data(i, COL_DATA.C_MONEY_CODE) & "|"
          strprint = strprint & Format_Money(mCArray_Data(i, COL_DATA.C_REQ_AMT)) & "||"
          strprint = strprint & ThaiShortDate(mCArray_Data(i, COL_DATA.C_RESERVE_DATE)) & "|"
          strprint = strprint & mCArray_Data(i, COL_DATA.C_DOC_NO) & "|"
          strprint = strprint & ThaiShortDate(mCArray_Data(i, COL_DATA.C_REQ_DATE)) & "|"
          strprint = strprint & ThaiShortDate(mCArray_Data(i, COL_DATA.C_LOADED_DATE)) & "|"
          strprint = strprint & mCArray_Data(i, COL_DATA.c_req_no) & "|"
          strprint = strprint & mCArray_Data(i, COL_DATA.C_REMARK) & ";"
          
          Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), COLUMN_ADJUST)
          
        Next i
        
        isLastPage = True
        
     .EndDoc
      
     Call PrintOverlayPageNo(mvsp)
      
     End With

      
   '///////////////////////////////  EndDoc  ///////////////////////////////////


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

   Dim pcol() As Long
   Dim tblBorder As TableBorderSettings
   Dim intFSize As Integer
   Dim blnFBold As Boolean
   Dim strParam As String
   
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
   
      Call .AddTable("^100|;", "", TITLE_NAME & " " & mParam("BUDGET_YEAR") & "|;", pcol())
      .StartTable
      Call .AddTable(">100|;", "", "วันที่พิมพ์ : " & GetServerUserDate(True) & "|;", pcol())
      Call .TableCell(False, tcFontBold, 1, 1)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 1)
      .EndTable
'      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      strParam = "เงื่อนไข :  " & "หน่วยงาน: " & mParam("ORG_NAME") '& ",  ปีงบประมาณ: " & mParam("BUDGET_YEAR")
      If mParam("FROM_REQ_DATE") <> "" Then
         If mParam("TO_REQ_DATE") <> mParam("FROM_REQ_DATE") Then
            strParam = strParam & ", ตั้งแต่วันที่: " & ThaiLongDate(DateDMY2YMD(mParam("FROM_REQ_DATE"))) & " -  " & ThaiLongDate(DateDMY2YMD(mParam("TO_REQ_DATE"))) & "|;"
         Else
            strParam = strParam & ",  วันที:่ " & ThaiLongDate(DateDMY2YMD(mParam("FROM_REQ_DATE"))) & "|;"
         End If
      Else
         strParam = strParam & "|;"
      End If
      Call .AddTable("<100|;", "", strParam, pcol())
      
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
   Dim fbTemp As Boolean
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
    i = iHeader
   startY = mvsp.currentY
        
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 10)
   strprint = "ชื่อเจ้าหนี้หรือผู้ขอเบิก|แหล่ง|จำนวนเงิน|ลายมือชื่อ|วันที่|เลขที่ บส|ตั้งเบิก|||หมายเหตุ;"
   Call mvsp.AddTable(COLUMN_FORMAT2, "", strprint, pcol())
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT2, 7, 9)
   
   strprint = "|ของเงิน||ผู้รับหลักฐาน|||วันที่ ขบ|วันที่ SAP R/3|เลขที่ ขบ|;"
   Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
   Call DrawLineVerticalSpecial(mvsp, pcol(), COLUMN_FORMAT2, 1, startY, mvsp.currentY)
   
   
'   With mvsp
'      .FontName = G_FONTNAMEHEADER
'      .FontSize = G_FONTSIZEHEADER
'
'      tbdTemp = .TableBorder
'      fbTemp = .FontBold
'      i = iHeader
'
'      .FontBold = True
'      .TableBorder = tbAll
'      .StartTable
'      strprint = "ชื่อเจ้าหนี้หรือผู้ขอเบิก|แหล่ง|จำนวนเงิน|ลายมือชื่อ|วันที่|เลขที่ บส|ตั้งเบิก|||หมายเหตุ;"
'      Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
'      strprint = "|ของเงิน||ผู้รับหลักฐาน|||วันที่ ขบ|วันที่ SAP R/3|เลขที่ ขบ|;"
'      Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
'      Call .TableCell(3, tcColSpan, 1, 7, 1, 9)
'      Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
'      Call .TableCell(2, tcRowSpan, 1, 2, 2, 2)
'      Call .TableCell(2, tcRowSpan, 1, 3, 2, 3)
'      Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)
'      Call .TableCell(2, tcRowSpan, 1, 6, 2, 6)
'      Call .TableCell(2, tcRowSpan, 1, 10, 2, 10)
'      .EndTable
'      .TableBorder = tbdTemp
'      .FontBold = fbTemp
'
'
'   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub








