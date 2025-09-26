VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR418"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR418"
Private Const SCREEN_ID = "ACCR418"
Private Const TITLE_NAME = "รายงานกำไรขาดทุน การจำหน่ายครุภัณฑ์สำรวจ"
Private Const C_ORIENTATION = orPortrait

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String
Private DETAIL_SUM_FORMAT As String

Private mCArray As CgrdArray
Private mCArray2 As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Dim stmp As String
Private sFirst_date As String
Private sLast_date As String

Private blnLastRecord As Boolean

Dim check As Double
Dim rowCount As Long
Dim tmpi As Long
Dim tmphead As String


Private Enum COL
   C_SURVEY_TYPE_CODE
   C_SURVEY_NO
   C_USEFUL_LIFE
   C_ASSET_OF_MONTH
   C_DEPREC_ACCR
   C_PROFIT_LOSS
   C_COUNT
End Enum

Private Enum COL_DET
   C_SURVEY_TYPE_CODE
   C_SUM_ASSET_OF_MONTH
   C_SUM_DEPREC_ACCR
   C_SUM_PROFIT_LOSS
   C_QTY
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
   Set mCArray = Nothing
   Set mCArray2 = Nothing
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

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim pData() As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim i As Long
   Dim j As Long
   Dim cls As clsPipeData
   Dim iRowCount As Long

   GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.init(COL.C_COUNT)
   Set cls = New clsPipeData
   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "MONTH_FR", mParam("MONTH_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "MONTH_TO", mParam("MONTH_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SURVEY_TYPE_ID", mParam("SURVEY_TYPE_ID")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A4_RepACCR418", lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   

'   'Check data
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   iRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   sFirst_date = ThaiShortDate2(SASDGetValue(gSaSc, lngSout, "FIRST_DATE"))
   sLast_date = ThaiShortDate2(SASDGetValue(gSaSc, lngSout, "LAST_DATE"))

   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, iRowCount, COL.C_COUNT, lngSout)
   Call cls.SetValue(COL.C_SURVEY_TYPE_CODE, "SURVEY_TYPE_CODE")
   Call cls.SetValue(COL.C_SURVEY_NO, "SURVEY_NO")
   Call cls.SetValue(COL.C_USEFUL_LIFE, "USEFUL_LIFE")
   Call cls.SetValue(COL.C_ASSET_OF_MONTH, "ASSET_OF_MONTH")
   Call cls.SetValue(COL.C_DEPREC_ACCR, "DEPREC_ACCR")
   Call cls.SetValue(COL.C_PROFIT_LOSS, "PROFIT_LOSS")

'    'Output
   For i = 0 To iRowCount - 1
      ReDim pData(COL.C_COUNT) As String
      ReDim pData(0 To COL.C_COUNT) As String
      pData(COL.C_SURVEY_TYPE_CODE) = cls.GetValue(COL.C_SURVEY_TYPE_CODE)
      pData(COL.C_SURVEY_NO) = cls.GetValue(COL.C_SURVEY_NO)
      pData(COL.C_USEFUL_LIFE) = cls.GetValue(COL.C_USEFUL_LIFE)
      pData(COL.C_ASSET_OF_MONTH) = Format_Money2(cls.GetValue(COL.C_ASSET_OF_MONTH))
      pData(COL.C_DEPREC_ACCR) = Format_Money2(cls.GetValue(COL.C_DEPREC_ACCR))
      pData(COL.C_PROFIT_LOSS) = Format_Money2(cls.GetValue(COL.C_PROFIT_LOSS))
      mCArray.Add pData
   Next i

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub PrintDetail()
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim strprint As String
   Dim pcol() As Long
   Dim tmpDate As String
   Dim strDate As String
   Dim oldReqname As String
   Dim count As Long
   
   Dim sum1 As Double
   Dim sum2 As Double
   Dim sum3 As Double
   Dim qty As Long
   
   Dim sCode As String
   Dim count2 As Double
   Dim sumbot As Double
   Dim pData() As String
   Dim sTypeCode As String
   Dim tmp(3) As String
   
   Dim totAssetOfMonth As Double
   Dim totDeprecAccr As Double
   Dim totProfitLoss As Double

   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "^7|^7|^15|^10|^17|^17|^17;"
   DETAIL_FORMAT = "^7|^7|^15|^10|>17|>17|>17;"
   DETAIL_SUM_FORMAT = "^0|^0|^0|^39|>17|>17|>17;"
                                     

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
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      count = 0

      
      
      .TableBorder = tbAll


'         If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
      Set mCArray2 = New CgrdArray
      Call mCArray2.init(COL_DET.C_COUNT)

      .FontBold = False

      '=======================================
      blnLastRecord = False
      For i = 1 To mCArray.ItemCount
         If mCArray(i, COL.C_SURVEY_TYPE_CODE) = mCArray(i - 1, COL.C_SURVEY_TYPE_CODE) Then
            sCode = ""
            sum1 = sum1 + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_OF_MONTH)))
            sum2 = sum2 + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_ACCR)))
            sum3 = sum3 + CDbl(Unformat_Money(mCArray(i, COL.C_PROFIT_LOSS)))
            qty = qty + 1
         Else
            count = count + 1
            If i <> 1 Then
               ReDim pData(COL_DET.C_COUNT) As String
               ReDim pData(0 To COL_DET.C_COUNT) As String
               pData(COL_DET.C_SURVEY_TYPE_CODE) = sTypeCode
               pData(COL_DET.C_SUM_ASSET_OF_MONTH) = sum1
               pData(COL_DET.C_SUM_DEPREC_ACCR) = sum2
               pData(COL_DET.C_SUM_PROFIT_LOSS) = sum3
               pData(COL_DET.C_QTY) = qty
               mCArray2.Add pData
            End If
   
            sCode = mCArray(i, COL.C_SURVEY_TYPE_CODE)
            sum1 = CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_OF_MONTH)))
            sum2 = CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_ACCR)))
            sum3 = CDbl(Unformat_Money(mCArray(i, COL.C_PROFIT_LOSS)))
            qty = 1
            sTypeCode = mCArray(i, COL.C_SURVEY_TYPE_CODE)
         End If


         totAssetOfMonth = totAssetOfMonth + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_OF_MONTH)))
         totDeprecAccr = totDeprecAccr + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_ACCR)))
         totProfitLoss = totProfitLoss + CDbl(Unformat_Money(mCArray(i, COL.C_PROFIT_LOSS)))
              
        strprint = i & "|" & sCode & "|" & _
                       mCArray(i, COL.C_SURVEY_NO) & "|" & mCArray(i, COL.C_USEFUL_LIFE) & "|" & _
                       mCArray(i, COL.C_ASSET_OF_MONTH) & "|" & _
                       mCArray(i, COL.C_DEPREC_ACCR) & "|" & mCArray(i, COL.C_PROFIT_LOSS) & "|;"
   
        Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "")
        check = i
   
      Next i

      If mCArray.ItemCount <> 0 Then
         ReDim pData(COL_DET.C_COUNT) As String
         ReDim pData(0 To COL_DET.C_COUNT) As String
         pData(COL_DET.C_SURVEY_TYPE_CODE) = sTypeCode
         pData(COL_DET.C_SUM_ASSET_OF_MONTH) = sum1
         pData(COL_DET.C_SUM_DEPREC_ACCR) = sum2
         pData(COL_DET.C_SUM_PROFIT_LOSS) = sum3
         pData(COL_DET.C_QTY) = qty
         mCArray2.Add pData
      End If
      

 '=== Print Total Record ===
      .FontBold = True
      strprint = "|||รวมทั้งสิ้น|" & _
                         Format_Money(CStr(totAssetOfMonth)) & "|" & _
                         Format_Money(CStr(totDeprecAccr)) & "|" & Format_Money(CStr(totProfitLoss)) & "|;"

      Call .AddTable_MAdj(DETAIL_SUM_FORMAT, strprint, pcol(), "")
      blnLastRecord = True
'==========================================================

      .FreeLine
      .TableBorder = tbNone
      .FontBold = False
      tmp(1) = "-"
      tmp(2) = "-"
      tmp(3) = "-"
         
      For i = 1 To mCArray2.ItemCount
         If mCArray.ItemCount <> 0 Then
             tmp(1) = Format_Number(mCArray2(i, COL_DET.C_SUM_ASSET_OF_MONTH))
             tmp(2) = Format_Number(mCArray2(i, COL_DET.C_SUM_DEPREC_ACCR))
             tmp(3) = Format_Number(mCArray2(i, COL_DET.C_SUM_PROFIT_LOSS))
         End If
         strprint = "ประเภท" & "|" & mCArray2(i, COL_DET.C_SURVEY_TYPE_CODE) & " - " & Format_Number(mCArray2(i, COL_DET.C_QTY), 0) & "|" _
            & " กำไร/ขาดทุน " & "|" & tmp(3) & "|" & " บาท " & "|;"
'         Call .AddTable_MAdj("^7|^7|>10|>5|>10|>12|>13|<13|>13;", strprint, pcol(), "")
         Call .AddTable_MAdj("^7|<14|>12|>13|<6|>30;", strprint, pcol(), "")
      Next i

      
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
On Error GoTo ErrHandle
   
   mvsp.CancelPrintFile = mvsp.SaveFile And Not blnLastRecord
   
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
   
   mvsp.CancelPrintFile = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strTmp As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strFormat As String
   
   With mvsp
   
      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP


      Call .AddTable("^100|;", "", TITLE_NAME & "|;", pcol())
      strTmp = "|ปีงบประมาณ " & mParam("BUDGET_YEAR")
      If mParam("MONTH_FR") <> "" Then
         strTmp = strTmp & " เดือน" & LongMonthTH(mParam("MONTH_FR"))
         If mParam("MONTH_FR") <> mParam("MONTH_TO") Then
            strTmp = strTmp & " - " & LongMonthTH(mParam("MONTH_TO"))
         End If
      End If
         
      .StartTable
         Call .AddTable("^25|^50|>25|;", "", strTmp & "|วันที่พิมพ์ " & GetServerUserDate(True) & ";", pcol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable

      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      If Not blnLastRecord Then
         strTmp = "เงื่อนไข : "
         If mParam("SURVEY_TYPE_NAME") <> "" Then
            strTmp = strTmp & "ประเภทครุภัณฑ์ " & mParam("SURVEY_TYPE_NAME")
         End If
         strTmp = strTmp & "|;"
   
         Call .AddTable("<100|;", "", strTmp, pcol())
         
         Call PrintHeader
      End If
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
   
      With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
   strprint = "ลำดับที่|ประเภท|หมายเลขครุภัณฑ์|อายุการใช้งาน|ราคาได้มา|ค่าเสื่อมราคาสะสม|กำไร/ขาดทุน"
   Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
   End With

   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub








