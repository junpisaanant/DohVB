VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR405"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements clsReport

Private Const MODULE_NAME = "clsRptACCR405"
Private Const SCREEN_ID = "ACCR405"
Private Const TITLE_NAME = "รายงาน เพิ่ม/ลด ทรัพย์สินถาวร"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String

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
Dim stmp As String
Private sFirst_date As String
Private sLast_date As String

Private blnLastRecord As Boolean

Dim rowCount As Long
Dim tmpi As Long
Dim tmphead As String

Private Enum COL
   C_REG_TYPE
   C_ASSET_VALUE
   C_ASSET_DEC_INC
   C_DEPREC_FORWARD
   C_DEPREC_VALUE
   C_ASSET_DEC
   C_ASSET_INC
   C_DEPREC_SOLD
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
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim rowCount As Long

GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.init(COL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_FR", mParam("MONTH_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_TO", mParam("MONTH_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", "F") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A4_RepACCR405", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT


'   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   sFirst_date = ThaiShortDate2(SASDGetValue(gSaSc, rcode, "FIRST_DATE"))
   sLast_date = ThaiShortDate2(SASDGetValue(gSaSc, rcode, "LAST_DATE"))

   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.C_REG_TYPE, "REG_TYPE")
   Call cls.SetValue(COL.C_ASSET_VALUE, "ASSET_VALUE")
   Call cls.SetValue(COL.C_ASSET_DEC_INC, "ASSET_DEC_INC")
   Call cls.SetValue(COL.C_DEPREC_VALUE, "DEPREC_VALUE")
   Call cls.SetValue(COL.C_DEPREC_FORWARD, "DEPREC_FORWARD")
   Call cls.SetValue(COL.C_ASSET_DEC, "ASSET_DEC")
   Call cls.SetValue(COL.C_ASSET_INC, "ASSET_INC")
   Call cls.SetValue(COL.C_DEPREC_SOLD, "DEPREC_SOLD")

'    'Output
   For i = 0 To rowCount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.C_REG_TYPE) = cls.GetValue(COL.C_REG_TYPE)
      pData(COL.C_ASSET_VALUE) = Format_Money(cls.GetValue(COL.C_ASSET_VALUE))
      pData(COL.C_ASSET_DEC_INC) = Format_Money(cls.GetValue(COL.C_ASSET_DEC_INC))
      pData(COL.C_DEPREC_FORWARD) = Format_Money(cls.GetValue(COL.C_DEPREC_FORWARD))
      pData(COL.C_DEPREC_VALUE) = Format_Money(cls.GetValue(COL.C_DEPREC_VALUE))
      pData(COL.C_ASSET_DEC) = Format_Money(cls.GetValue(COL.C_ASSET_DEC))
      pData(COL.C_ASSET_INC) = Format_Money(cls.GetValue(COL.C_ASSET_INC))
      pData(COL.C_DEPREC_SOLD) = Format_Money(cls.GetValue(COL.C_DEPREC_SOLD))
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
Dim Asum As Double
Dim Dsum As Double
Dim Vsum As Double
Dim Tsum As Double
Dim sum1 As Double
Dim sum2 As Double
Dim sum21 As Double
Dim sum3 As Double
Dim sum4 As Double
Dim sum5 As Double
Dim sum6 As Double
Dim sum7 As Double
Dim sum8 As Double
Dim tmp_Asum As String
Dim tmp_Dsum As String
Dim tmp_Tsum As String
Dim count2 As Double
Dim sumbot As Double


      C_HEAD_FILE_FORMAT = "^100|;"
      COLUMN_FORMAT = "!0|^10|^10|^10|^10|^10|^10|^10|^10|^!10;"
      DETAIL_FORMAT = "!0|<10|>10|>10|>10|>10|>10|>10|>10|>!10;"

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
         .FontSize = G_FONTSIZEDETAIL - 1
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         count = 1
         
         .TableBorder = tbColumns
         .FontBold = True
         Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 10)
         strprint = "|รายละเอียด|ทรัพย์สินยกมา|ทรัพย์สินเพิ่ม|ทรัพย์สินลด|รวมทรัพย์สิน|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคาสะสม|ทรัพย์สินสุทธิ"
         Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
         
         strprint = "||"
         If sFirst_date <> "" Then
            strprint = strprint & sFirst_date & "|"
            Else: strprint = strprint & "|"
         End If
         If mParam("MONTH_FR") = "" Then
            strprint = strprint & "ระหว่างปี|ระหว่างปี|"
            Else: strprint = strprint & "ระหว่างเดือน|ระหว่างเดือน|"
         End If
         If sLast_date <> "" Then
            strprint = strprint & "ณ " & sLast_date & "|"
            Else: strprint = strprint & "|"
         End If
         strprint = strprint & "สะสมยกมา|"
          If mParam("MONTH_FR") <> "" Then
            strprint = strprint & "เดือน " & ShortMonthTH(mParam("MONTH_FR")) & IIf(mParam("MONTH_TO") <> mParam("MONTH_FR"), "-" & ShortMonthTH(mParam("MONTH_TO")), "") & "|"
         Else: strprint = strprint & "ปี " & mParam("BUDGET_YEAR") & "|"
         End If
         If sLast_date <> "" Then
            strprint = strprint & "ณ " & sLast_date & "|"
            Else: strprint = strprint & "|"
         End If
         If sLast_date <> "" Then
            strprint = strprint & "ณ " & sLast_date & "|"
            Else: strprint = strprint & "|"
         End If
         Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
      
         strprint = "||||||"
         If sFirst_date <> "" Then
            strprint = strprint & sFirst_date & "|"
            Else: strprint = strprint & "|"
         End If
         strprint = strprint & "||"
         Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
      
         Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 10)

         .TableBorder = tbAll
         .FontBold = False


      '=======================================
            blnLastRecord = False
            For i = 1 To mCArray.ItemCount
            Asum = CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE))) + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC_INC)))
            'Dsum = CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD))) + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE)))
            'Dsum = CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD))) + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE))) - CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_SOLD)))
            Vsum = CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE))) - CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_SOLD)))
            Dsum = CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD))) + Vsum
            Tsum = Asum - Dsum

            sum1 = sum1 + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE)))
            sum2 = sum2 + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_INC)))
            sum21 = sum21 + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC)))
            sum3 = sum3 + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD)))
            sum4 = sum4 + Vsum
            sum5 = sum5 + Asum
            sum6 = sum6 + Dsum
            sum7 = sum7 + Tsum
            tmp_Asum = Format_Money(CStr(Asum))
            tmp_Dsum = Format_Money(CStr(Dsum))
            tmp_Tsum = Format_Money(CStr(Tsum))
            
            If tmp_Asum = "-" Then tmp_Asum = ""
            If tmp_Dsum = "-" Then tmp_Dsum = ""
            If tmp_Tsum = "-" Then tmp_Tsum = ""
            If mCArray(i, COL.C_ASSET_VALUE) = "-" Then mCArray(i, COL.C_ASSET_VALUE) = ""
            If mCArray(i, COL.C_ASSET_INC) = "-" Then mCArray(i, COL.C_ASSET_INC) = ""
            If mCArray(i, COL.C_ASSET_DEC) = "-" Then mCArray(i, COL.C_ASSET_DEC) = ""
            If mCArray(i, COL.C_ASSET_DEC_INC) = "-" Then mCArray(i, COL.C_ASSET_DEC_INC) = ""
            If mCArray(i, COL.C_DEPREC_FORWARD) = "-" Then mCArray(i, COL.C_DEPREC_FORWARD) = ""
            mCArray(i, COL.C_DEPREC_VALUE) = Format_Money(CStr(Vsum))
            If mCArray(i, COL.C_DEPREC_VALUE) = "-" Then mCArray(i, COL.C_DEPREC_VALUE) = 0

'            strPrint = "|" & mCArray(i, COL.C_REG_TYPE) & "|" & _
'                           mCArray(i, COL.C_ASSET_VALUE) & "|" & mCArray(i, COL.C_ASSET_INC) & "|" & mCArray(i, COL.C_ASSET_DEC) & "|" & tmp_Asum & "|" & _
'                           mCArray(i, COL.C_DEPREC_FORWARD) & "|" & mCArray(i, COL.C_DEPREC_VALUE) & "|" & tmp_Dsum & "|" & _
'                           tmp_Tsum & "|;"

            strprint = "|" & mCArray(i, COL.C_REG_TYPE) & "|" & _
                           mCArray(i, COL.C_ASSET_VALUE) & "|" & mCArray(i, COL.C_ASSET_INC) & "|" & mCArray(i, COL.C_ASSET_DEC) & "|" & tmp_Asum & "|" & _
                           mCArray(i, COL.C_DEPREC_FORWARD) & "|" & mCArray(i, COL.C_DEPREC_VALUE) & "|" & tmp_Dsum & "|" & _
                           tmp_Tsum & "|;"
                        
            Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "")

          Next i

         strprint = "|รวม|" & Format_Money(CStr(sum1)) & "|" & Format_Money(CStr(sum2)) & "|" & Format_Money(CStr(sum21)) & "|" & Format_Money(CStr(sum5)) & "|" & _
                           Format_Money(CStr(sum3)) & "|" & Format_Money(CStr(sum4)) & "|" & Format_Money(CStr(sum6)) & "|" & Format_Money(CStr(sum7)) & "|;"
         Call .AddTable_MAdj("!0|^10|>10|>10|>10|>10|>10|>10|>10|>!10;", strprint, pcol(), "")


         blnLastRecord = True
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

      Call .AddTable("^25|^45|>30|;", "", "|รายงาน เพิ่ม/ลด ทรัพย์สินถาวร||;", pcol())
      strTmp = "|ปีงบประมาณ " & mParam("BUDGET_YEAR")
      If mParam("MONTH_FR") <> "" Then
         strTmp = strTmp & " เดือน" & LongMonthTH(mParam("MONTH_FR"))
         If mParam("MONTH_TO") <> mParam("MONTH_FR") Then
            strTmp = strTmp & " - " & LongMonthTH(mParam("MONTH_TO"))
         End If
      End If
         
      .StartTable
         Call .AddTable("^25|^45|>30|;", "", strTmp & "|วันที่พิมพ์ " & GetServerUserDate(True) & ";", pcol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable

      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      strTmp = "" 'เงื่อนไข : ปีงบประมาณ " & mParam("BUDGET_YEAR")
'            If mParam("MONTH_FR") <> "" Then strTmp = strTmp & "เดือน " & LongMonthTH(mParam("MONTH_FR")) & IIf(mParam("MONTH_TO") <> mParam("MONTH_FR"), "-" & LongMonthTH(mParam("MONTH_TO")), "")
'            strTmp = strTmp & "|;"

      'Call .AddTable("<100|;", "", strTmp, pcol())
      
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
   mvsp.FontSize = G_FONTSIZEHEADER - 1
   mvsp.FontBold = True
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub




