VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR122"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR122"
Private Const SCREEN_ID = "EMSR122"
Private Const TITLE_NAME = "บัญชีหมายเลขรหัสกรมฯ (แสดงศูนย์เครื่องจักรกล)"
Private Const C_ORIENTATION = orPortrait


Private Const CONST_COL_SYMBOL = "|"
Private Const CONST_ROW_SYMBOL = ";"
Private Const CONST_COL_SYMBOL2 = "`"
Private Const CONST_ROW_SYMBOL2 = "~"


Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>26;"

Private Const COLUMN_FORMAT  As String = "^7|^20|^25|^12|^36;"
Private Const DETAIL_FORMAT  As String = "^7|^20|<25|^12|<36;"

Private Const CONST_COL_COUNT = 6
Private Const CONST_F_DOH_NO = 0
Private Const CONST_CHASSIS_NUM = 1
Private Const CONST_LICENSE_NUM = 2
Private Const CONST_OWNER_ORG_CODE = 3
Private Const CONST_OWNER_ORG_NAME = 4
Private Const CONST_NO = 5
'Private Const CONST_DOH_NO = 4

Private CONST_EQ_MAKE_CODE As String
Private CONST_EQ_MAKE_NAME As String
Private CONST_EQ_MODEL_CODE As String
Private CONST_EQ_MODEL_NAME As String
Private CONST_QUANTITY As String
Private CONST_COST As Double
Private CONST_EQ_CON_NO As String
Private CONST_DOC_DATE As String
Private CONST_PART_REQUEST_NO As String
Private CONST_PART_REQUEST_DATE As String
Private CONST_RECEIPT_DATE As String
Private CONST_LICENSE_DATE As String


Private mCOL_SYMBOL As String
Private mROW_SYMBOL As String


Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Dim flaglastrec As Boolean

Private mOverlayY As Double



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
   Set mArray = Nothing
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
'Set mcgrdArray = RHS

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
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function






Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

      If mVSP.SaveFile Then
        If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
      
      If flaglastrec = True Then mVSP.CancelPrintFile = False
      
      Call PrintFooter
      
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim pCol() As Long
   
   With mVSP
      
      'TextAlign = mVSP.TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If

      
      ' ======= Default Report Head  ================
      mOverlayY = .currentY
      
      .TableBorder = tbNone
      .FontName = G_FONTNAMETOP
      
      Call Print_Head_Report
       
      
      Call PrintHeader
      
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If .CancelPrintFile Then .CancelPrintFile = False
         End If
      End If
   
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String

   If Not mblnPrintHeader Then Exit Sub
   
   
   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbAll
      sTableHead = "คันที่|หมายเลขรหัสกรม|เลขตัวรถ|เลขทะเบียน|ประจำอยู่ที่;"
      Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RowCount As Long
Dim lngRowCount As Long, lngColCount As Long
Dim pData() As String, pDataReturn() As String
Dim i As Long
Dim strprint As String
Dim pCol() As Long

Dim lRows As Long, lCols As Long
Dim bEOF As Boolean
   GetData = False
   
   'mArray.Clear
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_NO", mParam("EQ_CON_NO")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_RepEMSR122", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    
   
   If Not SASDShow_Return_Get(gSaSc, rcode, errcode) Then
      If errcode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)
   
   
   For lRows = 0 To RowCount - 1
      lCols = 1
      sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", lRows)
      
      CONST_EQ_MAKE_CODE = GetParam(sData, lCols, bEOF)
      CONST_EQ_MAKE_NAME = GetParam(sData, lCols, bEOF)
      CONST_EQ_MODEL_CODE = GetParam(sData, lCols, bEOF)
      CONST_EQ_MODEL_NAME = GetParam(sData, lCols, bEOF)
      
      CONST_QUANTITY = GetParam(sData, lCols, bEOF)
      CONST_COST = GetParam(sData, lCols, bEOF)
      CONST_EQ_CON_NO = GetParam(sData, lCols, bEOF)
      CONST_DOC_DATE = GetParam(sData, lCols, bEOF)
      If CONST_DOC_DATE <> "" Then
         CONST_DOC_DATE = ThaiShortDate(CONST_DOC_DATE)
      End If
      
      CONST_PART_REQUEST_NO = GetParam(sData, lCols, bEOF)
      CONST_PART_REQUEST_DATE = GetParam(sData, lCols, bEOF)
      If CONST_PART_REQUEST_DATE <> "" Then
         CONST_PART_REQUEST_DATE = ThaiShortDate(CONST_PART_REQUEST_DATE)
      End If
      
      CONST_RECEIPT_DATE = GetParam(sData, lCols, bEOF)
      If CONST_RECEIPT_DATE <> "" Then
         CONST_RECEIPT_DATE = ThaiShortDate(CONST_RECEIPT_DATE)
      End If

      CONST_LICENSE_DATE = GetParam(sData, lCols, bEOF)
      If CONST_LICENSE_DATE <> "" Then
         CONST_LICENSE_DATE = ThaiShortDate(CONST_LICENSE_DATE)
      End If

   
      If bEOF Then Exit For
   Next lRows
   
   lngRowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_2"))
   lngColCount = val(SASDGetValue(gSaSc, rcode, "COL_COUNT_2"))
   If lngRowCount > 0 Then
      ReDim pDataReturn(0 To lngColCount - 1) As String
      ReDim pData(0 To CONST_COL_COUNT - 1) As String
   End If
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT_2")
   RowCount = val(sData)
   mArray.Clear
   mArray.init (CONST_COL_COUNT)

      For i = 0 To RowCount - 1
         lCols = 1
         sData = SASDGetValue_Array(gSaSc, rcode, "RECORD_2", i)
         pData(CONST_NO) = i + 1
         pData(CONST_F_DOH_NO) = Format_DohId(GetParam(sData, lCols, bEOF))
         pData(CONST_CHASSIS_NUM) = GetParam(sData, lCols, bEOF)
         pData(CONST_LICENSE_NUM) = GetParam(sData, lCols, bEOF)
         pData(CONST_OWNER_ORG_CODE) = GetParam(sData, lCols, bEOF)
         pData(CONST_OWNER_ORG_NAME) = GetParam(sData, lCols, bEOF)
         mArray.Add pData()
         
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


Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long
      Operate = False
      
      Dim arrRow() As String
      Dim arrCol() As String
      If Not GetData(errcode) Then Exit Function
      
      
      With mVSP
      .MarginTop = G_MARGINTOP
         .Orientation = C_ORIENTATION
         .MarginBottom = G_MARGINBOTTOM
         .MarginLeft = G_MARGINLEFT
         .MarginRight = G_MARGINRIGHT
         
         .StartDoc
         
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll

         For i = 1 To mArray.ItemCount

               mCOL_SYMBOL = CONST_COL_SYMBOL
               mROW_SYMBOL = CONST_ROW_SYMBOL
               
               strprint = Format(mArray(i, CONST_NO), "#,##0") & mCOL_SYMBOL
               strprint = strprint & mArray(i, CONST_F_DOH_NO) & mCOL_SYMBOL
               strprint = strprint & mArray(i, CONST_CHASSIS_NUM) & mCOL_SYMBOL
               strprint = strprint & mArray(i, CONST_LICENSE_NUM) & mCOL_SYMBOL
               If mArray(i, CONST_OWNER_ORG_CODE) <> "" Then
                  strprint = strprint & Format_Org(mArray(i, CONST_OWNER_ORG_CODE)) & " " & mArray(i, CONST_OWNER_ORG_NAME) & mROW_SYMBOL
               Else
                  strprint = strprint & mROW_SYMBOL
               End If
               
               arrCol = Split(strprint, CONST_COL_SYMBOL)
               If UBound(arrCol) > CONST_COL_COUNT Then
                  mCOL_SYMBOL = CONST_COL_SYMBOL2
               End If
               arrRow = Split(strprint, CONST_ROW_SYMBOL)
               If UBound(arrRow) > 1 Then
                  mROW_SYMBOL = CONST_COL_SYMBOL2
               End If
               .TableSep = mCOL_SYMBOL & mROW_SYMBOL
                           
               If mROW_SYMBOL <> CONST_ROW_SYMBOL Or mCOL_SYMBOL <> CONST_COL_SYMBOL Then
                  strprint = Format(mArray(i, CONST_NO), "#,##0") & mCOL_SYMBOL
                  strprint = strprint & mArray(i, CONST_F_DOH_NO) & mCOL_SYMBOL
                  strprint = strprint & mArray(i, CONST_CHASSIS_NUM) & mCOL_SYMBOL
                  strprint = strprint & mArray(i, CONST_LICENSE_NUM) & mCOL_SYMBOL
                  If mArray(i, CONST_OWNER_ORG_CODE) <> "" Then
                     strprint = strprint & Format_Org(mArray(i, CONST_OWNER_ORG_CODE)) & " " & mArray(i, CONST_OWNER_ORG_NAME) & mROW_SYMBOL
                  Else
                     strprint = strprint & mROW_SYMBOL
                  End If
               End If
         
         
               Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , False, True)

         Next i
         
         flaglastrec = True
         .TableBorder = tbNone
         .EndDoc
   
      End With
   
      Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)
   
      Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg

End Function


Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String
Dim strfontsize As Long

   strfontsize = mVSP.FontSize
   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.FontSize = G_FONTSIZEBOTTOM
   mVSP.FontBold = G_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.currentX = XX
   mVSP.currentY = yy
   mVSP.FontSize = strfontsize
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub


Private Sub Print_Head_Report()
On Error GoTo ErrHandle
Dim strFormat As String
Dim pCol() As Long
Dim strDate As String
   strDate = GetServerUserDate(True)
   With mVSP
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME & "|" & ";", pCol, , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(16, tcFontSize, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
      .FontSize = G_FONTSIZEDETAIL
      
      strFormat = "<7|<68|>25;"
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", "||วันที่พิมพ์ : " & strDate & ";", pCol, , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontBold, 1, 3)
      .EndTable
      
      strFormat = "<7|<40|<8|<8|^15|^12|<10;"
      .StartTable
         Call .AddTable(strFormat, "", "รุ่น" & "|" & CONST_EQ_MODEL_CODE & Space$(1) & CONST_EQ_MODEL_NAME & "|จำนวน |" & Format$(CONST_QUANTITY, "#,##0") & "|คัน  ราคาคันละ  |" & Format$(CONST_COST, "#,##0.00") & "|" & "บาท" & ";", pCol, , , , , False, True)
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(True, tcFontBold, 1, 3)
         Call .TableCell(True, tcFontBold, 1, 5)
         Call .TableCell(True, tcFontBold, 1, 7)
      .EndTable
      
      strFormat = "<20|<40|<9|<32;"
      .StartTable
         Call .AddTable(strFormat, "", "ตามสัญญาเลขที่ " & "|" & CONST_EQ_CON_NO & "|ลงวันที่  |" & CONST_DOC_DATE & ";", pCol, , , , , False, True)
         Call .TableCell(True, tcFontBold, 1, 1)
      .EndTable
      
      strFormat = "<15|<30|<9|<46;"
      .StartTable
         Call .AddTable(strFormat, "", "ใบเบิกเลขที่ " & "|" & CONST_PART_REQUEST_NO & "|ลงวันที่  |" & CONST_PART_REQUEST_DATE & ";", pCol, , , , , False, True)
         Call .TableCell(True, tcFontBold, 1, 1)
      .EndTable
      
      strFormat = "<35|<15|<15|<35;"
      .StartTable
         Call .AddTable(strFormat, "", "คณะกรรมการตรวจรับเมื่อวันที่ " & "|" & CONST_RECEIPT_DATE & "|จดทะเบียนวันที่  |" & CONST_LICENSE_DATE & ";", pCol, , , , , False, True)
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(True, tcFontBold, 1, 3)
      .EndTable
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Head_Report")
   Err.Raise gErrhandler.LastErrNo, "Print_Head_Report", gErrhandler.LastErrMsg
End Sub



