VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR403"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private mRptDpFormular As clsRptDpFormular
Private Const MODULE_NAME = "clsRptACCR403"
Private Const SCREEN_ID = "ACCR403"
Private Const TITLE_NAME = "รายงานรายละเอียดค่าเสื่อมราคา ครุภัณฑ์สำนักงาน"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String

Private mCArray As CgrdArray
Private mCArray2 As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnPrintFormular As Boolean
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
C_EQ_TYPE_NAME
C_OFF_EQ_NO
C_OFF_EQ_USEFUL_LIFE
C_ASSET_VALUE
C_DEPREC_FORWARD
C_DEPREC_VALUE
C_RECEIVE_DATE
C_DISPOSAL_DATE
C_ASSET_OFF_EQ_NAME
C_REMARK
C_DEPREC_RATE
count
End Enum

Private Enum DCOL
   C_RATE_CODE
   C_DESCRIPTION
   C_DCOUNT
End Enum

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mRptDpFormular = New clsRptDpFormular
   mblnPrintHeader = True
   mblnNewPage = True
   mblnBfooter = True
   mblnPrintFormular = False
    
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
   Set mRptDpFormular = Nothing
   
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
Dim rowCount As Long
Dim rowCount2 As Long

GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.init(COL.count)
   Set cls = New clsPipeData
   
   Set mCArray2 = New CgrdArray
   Call mCArray2.init(DCOL.C_DCOUNT)
   Set cls2 = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   '   1/11/59 edit
   If Not SASDAddVar(gSaSc, pSASD, "INTANGIBLE_FLAG", mParam("INTANGIBLE_FLAG")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_FR", mParam("MONTH_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_TO", mParam("MONTH_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TYPE_ID", mParam("OFF_EQ_TYPE_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_NO_FR", mParam("OFF_EQ_NO_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_NO_TO", mParam("OFF_EQ_NO_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_DATE_FR", DateDMY2YMD(mParam("RECEIVE_DATE_FROM"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_DATE_TO", DateDMY2YMD(mParam("RECEIVE_DATE_TO"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DIS_DATE_FR", DateDMY2YMD(mParam("DISPOSAL_DATE_FROM"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DIS_DATE_TO", DateDMY2YMD(mParam("DISPOSAL_DATE_TO"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEPREC_FLAG", mParam("DEPREC_FLAG")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A4_RepACCR403", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   

'   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   rowCount2 = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_2"))
   sFirst_date = ThaiShortDate2(SASDGetValue(gSaSc, rcode, "FIRST_DATE"))
   sLast_date = ThaiShortDate2(SASDGetValue(gSaSc, rcode, "LAST_DATE"))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.C_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(COL.C_OFF_EQ_NO, "OFF_EQ_NO")
   Call cls.SetValue(COL.C_OFF_EQ_USEFUL_LIFE, "OFF_EQ_USEFUL_LIFE")
   Call cls.SetValue(COL.C_ASSET_VALUE, "ASSET_VALUE")
   Call cls.SetValue(COL.C_DEPREC_FORWARD, "DEPREC_FORWARD")
   Call cls.SetValue(COL.C_DEPREC_VALUE, "DEPREC_VALUE")
   Call cls.SetValue(COL.C_RECEIVE_DATE, "RECEIVE_DATE")
   Call cls.SetValue(COL.C_DISPOSAL_DATE, "DISPOSAL_DATE")
   Call cls.SetValue(COL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
   Call cls.SetValue(COL.C_REMARK, "REMARK")
   Call cls.SetValue(COL.C_DEPREC_RATE, "DEPREC_RATE")

'    'Output
   For i = 0 To rowCount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.C_EQ_TYPE_NAME) = cls.GetValue(COL.C_EQ_TYPE_NAME)
      pData(COL.C_OFF_EQ_NO) = cls.GetValue(COL.C_OFF_EQ_NO)
      pData(COL.C_OFF_EQ_USEFUL_LIFE) = cls.GetValue(COL.C_OFF_EQ_USEFUL_LIFE)
      pData(COL.C_ASSET_VALUE) = Format_Money(cls.GetValue(COL.C_ASSET_VALUE))
      pData(COL.C_DEPREC_FORWARD) = Format_Money(cls.GetValue(COL.C_DEPREC_FORWARD))
      pData(COL.C_DEPREC_VALUE) = Format_Money(cls.GetValue(COL.C_DEPREC_VALUE))
      pData(COL.C_RECEIVE_DATE) = cls.GetValue(COL.C_RECEIVE_DATE)
      pData(COL.C_DISPOSAL_DATE) = cls.GetValue(COL.C_DISPOSAL_DATE)
      pData(COL.C_ASSET_OFF_EQ_NAME) = cls.GetValue(COL.C_ASSET_OFF_EQ_NAME)
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)
      pData(COL.C_DEPREC_RATE) = cls.GetValue(COL.C_DEPREC_RATE)
      mCArray.Add pData
   Next i
   
   Set cls2 = New clsPipeData
   Call cls2.init(gSaSc, ColumnPipe, rowCount2, DCOL.C_DCOUNT, rcode)
   Call cls2.SetValue(DCOL.C_RATE_CODE, "RATE_CODE")
   Call cls2.SetValue(DCOL.C_DESCRIPTION, "DESCRIPTION")
   '=== Output รายละเอียดวิธีการคิดค่าเสื่อมราคาสินทรัพย์
   ReDim pData(0 To DCOL.C_DCOUNT) As String
   For i = 0 To rowCount2 - 1
      pData(DCOL.C_RATE_CODE) = cls2.GetValue(DCOL.C_RATE_CODE)
      pData(DCOL.C_DESCRIPTION) = cls2.GetValue(DCOL.C_DESCRIPTION)
      
      mCArray2.Add pData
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
Dim Tsum As Double
Dim sum1 As Double
Dim sum2 As Double
Dim sum3 As Double
Dim sum4 As Double
Dim sum5 As Double
Dim sum6 As Double
Dim sum7 As Double
Dim sum8 As Double
Dim tmp_Dsum As String
Dim tmp_Tsum As String
Dim count2 As Double
Dim sumbot As Double
Dim sRemark As String

Dim sFormatSum As String

      C_HEAD_FILE_FORMAT = "^100|;"
      COLUMN_FORMAT = "!0|^5|^13|^12|^9|^5|^10|^10|^10|^9|^7|^!10;"
      DETAIL_FORMAT = "!0|^5|<13|^12|>9|^5|>10|>10|>10|>9|^7|<!10;"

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

          .TableBorder = tbAll
          .FontBold = False


      '=======================================
            blnLastRecord = False
            For i = 1 To mCArray.ItemCount
                Dsum = (CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD))) * 100) _
                                 + (CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE))) * 100)
                Tsum = (CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE))) * 100) - Dsum
                
                sum1 = sum1 + (CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE))) * 100)
                sum2 = sum2 + (CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD))) * 100)
                sum3 = sum3 + (CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE))) * 100)
                sum4 = sum4 + Dsum
                sum5 = sum5 + Tsum
                tmp_Dsum = Format_Money(CStr(Dsum / 100))
                tmp_Tsum = Format_Money(CStr(Tsum / 100))
                
                If tmp_Dsum = "-" Then tmp_Dsum = ""
                If tmp_Tsum = "-" Then tmp_Tsum = ""
                If mCArray(i, COL.C_ASSET_VALUE) = "-" Then mCArray(i, COL.C_ASSET_VALUE) = ""
                If mCArray(i, COL.C_DEPREC_FORWARD) = "-" Then mCArray(i, COL.C_DEPREC_FORWARD) = ""
                If mCArray(i, COL.C_DEPREC_VALUE) = "-" Then mCArray(i, COL.C_DEPREC_VALUE) = ""
                If mCArray(i, COL.C_DISPOSAL_DATE) <> "" Then
                   count2 = count2 + 1
                End If
                sRemark = mCArray(i, COL.C_DEPREC_RATE)
                If mCArray(i, COL.C_REMARK) <> "" Then
                    If sRemark <> "" Then sRemark = sRemark & " / "
                    sRemark = sRemark & mCArray(i, COL.C_REMARK)
                End If
                
                strprint = "|" & i & "|" & mCArray(i, COL.C_ASSET_OFF_EQ_NAME) & "|" & mCArray(i, COL.C_OFF_EQ_NO) & "|" & _
                               mCArray(i, COL.C_ASSET_VALUE) & "|" & mCArray(i, COL.C_OFF_EQ_USEFUL_LIFE) & "|" & _
                               mCArray(i, COL.C_DEPREC_FORWARD) & "|" & mCArray(i, COL.C_DEPREC_VALUE) & "|" & tmp_Dsum & "|" & _
                               tmp_Tsum & "|"
                               
               If mCArray(i, COL.C_DISPOSAL_DATE) <> "" Then
                   strprint = strprint & ThaiShortDate2(mCArray(i, COL.C_DISPOSAL_DATE)) & "|"
                ElseIf mCArray(i, COL.C_RECEIVE_DATE) <> "" Then
                   strprint = strprint & ThaiShortDate2(mCArray(i, COL.C_RECEIVE_DATE)) & "|"
                Else
                   strprint = strprint & "|"
                End If
                
                strprint = strprint & sRemark & "|;"
    
                Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "0|0|0.9|0|0|0|0|0|0|0|0|0")
                check = i
         Next i
         
         
         strprint = "|||รวมทั้งสิ้น|" & Format_Money(CStr(sum1 / 100)) & "||" & Format_Money(CStr(sum2 / 100)) & "|" & Format_Money(CStr(sum3 / 100)) & "|" & _
                           Format_Money(CStr(sum4 / 100)) & "|" & Format_Money(CStr(sum5 / 100)) & "|||;"
'         Call .AddTable_MAdj("!0|^30|>9|>5|>10|>10|>10|>9|^7|<!10;", strprint, pcol(), "")
         
         .StartTable
            sFormatSum = "!0|^0|<0|^30|>9|^5|>10|>10|>10|>9|^7|<!10;"
            Call .AddTable_MAdj(sFormatSum, strprint, pcol(), "")
            Call .TableCell(True, tcFontBold, 1, 4)
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 12)
        .EndTable
        
         check = check + 1
         sumbot = i - 1 - count2
         .TableBorder = tbNone
         strprint = "รวมอุปกรณ์สำนักงาน " & i - 1 & " - " & count2 & " = " & sumbot & " หน่วย|;"
         Call .AddTable_MAdj("100;", strprint, pcol(), "")

'============================================================================
         mblnPrintHeader = False
         .NewPage
         Call PrintDeprecFormular
         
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

Private Sub PrintDeprecFormular()
On Error GoTo ErrHandle

   Call mRptDpFormular.PrintDeprecFormular(mblnPrintFormular, mvsp, mCArray2)

'   Dim i As Long
'   Dim strprint As String
'   Dim pcol() As Long
'
'   Dim sRateCode As String
'   Dim dblTextHieght As Double
'   Dim dblTmpLine As Double
'
'   C_HEAD_FILE_FORMAT = "^100|;"
'   COLUMN_FORMAT = "^!0|^8|^!92;"
'   DETAIL_FORMAT = "^!0|^8|<!92;"
'
'   mblnPrintFormular = True
'
'   With mvsp
'
'      .FontName = G_FONTNAMEDETAIL
'      .FontSize = G_FONTSIZEDETAIL + 2
'      .FontBold = G_FONTBOLDDETAIL
'      .TableBorder = tbColumns
'      .FontBold = False
'
'      sRateCode = ""
'      For i = 1 To mCArray2.ItemCount
'            If sRateCode <> mCArray2(i, DCOL.C_RATE_CODE) Then
'              Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 1, 3)
'               sRateCode = mCArray2(i, DCOL.C_RATE_CODE)
'            Else
'               sRateCode = ""
'            End If
'
'            strprint = "|" & sRateCode & "|" & mCArray2(i, DCOL.C_DESCRIPTION)
'            dblTextHieght = 0
'            Call CalTable(mvsp, pcol, DETAIL_FORMAT, strprint, dblTextHieght)
'            If i + 1 = mCArray2.ItemCount And (.currentY + dblTextHieght + 100) > (.PageHeight - _
'                    .MarginBottom) Then
'              Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 1, 3)
'               .NewPage
'            End If
'
'            Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol, "0|0|0.96")
'
'            sRateCode = mCArray2(i, DCOL.C_RATE_CODE)
'            dblTmpLine = .currentY
'      Next i
'
'      .currentY = dblTmpLine
'      Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 1, 3)
'
'   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDeprecFormular")
   Err.Raise gErrhandler.LastErrNo, "PrintDeprecFormular", gErrhandler.LastErrMsg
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
   Dim sType As String
   
   Dim blnHaveData As Boolean
   
   With mvsp
   
    If Not mblnPrintFormular Then
       .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False) And IIf(mblnPrintHeader = False, False, True)
   Else
        .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
   End If
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP
      
       sType = mParam("INTANGIBLE_FLAG")
       If sType = "Y" Then
          sType = "สินทรัพย์ไม่มีตัวตน"
       Else
          sType = "สินทรัพย์ทั่วไป"
       End If

      Call .AddTable("^100|;", "", TITLE_NAME & "|;", pcol())
      strTmp = "|" & sType & " ปีงบประมาณ " & mParam("BUDGET_YEAR")
      If mParam("MONTH_FROM") <> "" Then
      strTmp = strTmp & " เดือน" & LongMonthTH(mParam("MONTH_FROM"))
         If mParam("MONTH_TO") <> mParam("MONTH_FROM") Then strTmp = strTmp & " - " & LongMonthTH(mParam("MONTH_TO"))
      End If
         
      .StartTable
         Call .AddTable("^25|^50|>25|;", "", strTmp & "|วันที่พิมพ์ " & GetServerUserDate(True) & ";", pcol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable

      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      blnHaveData = False
      strTmp = "เงื่อนไข : "
            
            If mParam("OFF_EQ_TYPE_ID") <> "" Then
               strTmp = strTmp & "ประเภทครุภัณฑ์ " & mParam("EQ_NAME")
               blnHaveData = True
            Else
               strTmp = strTmp & "ประเภทครุภัณฑ์ ทั้งหมด"
               blnHaveData = True
            End If
            
            If mParam("OFF_EQ_NO_FROM") <> "" Then
               strTmp = strTmp & IIf(blnHaveData, ", ", "")
               strTmp = strTmp & "หมายเลขครุภัณฑ์ " & mParam("OFF_EQ_NO_FROM") & " ถึง " & mParam("OFF_EQ_NO_TO")
               blnHaveData = True
            End If
            
            If mParam("RECEIVE_DATE_FROM") <> gConstMskDate Then
               strTmp = strTmp & IIf(blnHaveData, ", ", "")
               strTmp = strTmp & "วันที่ตรวจรับ " & mParam("RECEIVE_DATE_FROM") & " ถึง " & mParam("RECEIVE_DATE_TO")
               blnHaveData = True
            End If
            
            If mParam("DISPOSAL_DATE_FROM") <> gConstMskDate Then
               strTmp = strTmp & IIf(blnHaveData, ", ", "")
               strTmp = strTmp & "วันที่จำหน่าย " & mParam("DISPOSAL_DATE_FROM") & " ถึง " & mParam("DISPOSAL_DATE_FROM")
            End If
            
            strTmp = strTmp & IIf(blnHaveData, ", ", "")
            strTmp = strTmp & "ประเภทค่าเสื่อมฯ " & mParam("DEPREC_FLAG_NAME")
            strTmp = strTmp & "|;"

      If mblnPrintHeader Then
        Call .AddTable("<100|;", "", strTmp, pcol())
        Call PrintHeader
      Else
        Call PrintHeaderFormular
      End If
      
'      If check <= mCArray.ItemCount Then Call PrintHeader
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
   
   With mvsp
        mvsp.FontName = G_FONTNAMEHEADER
        mvsp.FontSize = G_FONTSIZEHEADER
        mvsp.FontBold = True
        tbdTemp = mvsp.TableBorder
        mvsp.TableBorder = tbColumns
   
         Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 12)
         strprint = "|ลำดับที่|รายการ|หมายเลขครุภัณฑ์|รวมทรัพย์สิน|อายุการ|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคาสะสม|ทรัพย์สินสุทธิ|วันที่ได้มา/|บัญชีอัตรา"
         Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
         strprint = "||||ราคา/หน่วย|ใช้งาน|สะสมยกมา|"
             If mParam("MONTH_FROM") <> "" Then
               strprint = strprint & "เดือน " & ShortMonthTH(mParam("MONTH_FROM")) & " - " & ShortMonthTH(mParam("MONTH_TO")) & "|"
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
            strprint = strprint & "จำหน่าย|ค่าเสื่อม/"
            Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
            strprint = "||||||"
            If sFirst_date <> "" Then
               strprint = strprint & sFirst_date & "|"
               Else: strprint = strprint & "|"
            End If
            strprint = strprint & "||||หมายเหตุ"
            Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")

      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 12)

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderFormular()
On Error GoTo ErrHandle

   Call mRptDpFormular.PrintHeaderFormular(mvsp)

'   Dim pcol() As Long
'   Dim tbdTemp As TableBorderSettings
'   Dim strprint  As String
'   Dim sTableHead As String
'   Dim i As Long
'
'   C_HEAD_FILE_FORMAT = "^100|;"
'   COLUMN_FORMAT = "^!0|^8|^!92;"
'   DETAIL_FORMAT = "^!0|^8|<!92;"
'
'   With mvsp
'        .FontName = G_FONTNAMEHEADER
'        .FontSize = G_FONTSIZEHEADER + 2
'        .FontBold = False
'        tbdTemp = .TableBorder
'        .TableBorder = tbNone
'
'        strprint = "การคิดค่าเสื่อมราคาสินทรัพย์|"
'        Call .AddTable_MAdj("<100|", strprint, pcol(), "")
'
'        .FontBold = True
'        .TableBorder = tbAll
'
'        strprint = "|รหัสบัญชี" & vbCrLf & "อัตราค่าเสื่อม" & "|วิธีการคิดค่าเสื่อมราคาสินทรัพย์"
'        Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
'
'   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderFormular")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderFormular", gErrhandler.LastErrMsg
End Sub
