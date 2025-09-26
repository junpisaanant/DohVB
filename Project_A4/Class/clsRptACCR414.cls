VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR414"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport

Private Const MODULE_NAME = "clsRptACCR414"
Private Const SCREEN_ID = "ACCR414"
Private Const TITLE_NAME = "รายงานสรุปค่าเสื่อมราคาเครื่องจักรกล (รูปแบบที่ 2)"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String
Private DETAIL_FORMAT_ADJ As String

Private mCArray As CgrdArray
Private mExcel As Object
Private WithEvents mVsp As SVSP
Attribute mVsp.VB_VarHelpID = -1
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
   C_EQ_TYPE_NAME
   C_EQ_TYPE_CODE
   C_COUNT
   C_NEW_CNT
   C_SOLD_CNT
   C_ASSET_VALUE
   C_ASSET_DEC_INC
   C_ASSET_SUM1
   C_DEPREC_FORWARD
   C_DEPREC_VALUE
   C_DEPREC_SUM
   C_TOTAL_SUM
   C_ASSET_INC
   C_ASSET_DEC
   C_DEPREC_ACCR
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

Private Function clsReport_ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(Errcode As Long) As Boolean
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
   Set mVsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   Call GetData(Errcode)
   If Errcode = RET_OK Or Errcode = RET_DATA_NOT_FOUND Then
      If Errcode = RET_DATA_NOT_FOUND Then
         mVsp.NewPage
      Else
         Call PrintDetail
      End If
      Previews = True
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Function GetData(Errcode As Long) As Boolean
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
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_FROM", mParam("MONTH_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_TO", mParam("MONTH_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", mParam("EQ_TYPE_CODE_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", mParam("EQ_TYPE_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK", mParam("ORG_TASK")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_COND_CODE", mParam("RENT_COND_CODE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GROUP_BY", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", "F") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A4_RepACCR414", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   '   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   sFirst_date = ThaiShortDate2(SASDGetValue(gSaSc, rcode, "FIRST_DATE"))
   sLast_date = ThaiShortDate2(SASDGetValue(gSaSc, rcode, "LAST_DATE"))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.C_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(COL.C_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(COL.C_COUNT, "COUNT")
   Call cls.SetValue(COL.C_NEW_CNT, "NEW_CNT")
   Call cls.SetValue(COL.C_SOLD_CNT, "SOLD_CNT")
   Call cls.SetValue(COL.C_ASSET_VALUE, "ASSET_VALUE")
   Call cls.SetValue(COL.C_ASSET_DEC_INC, "ASSET_DEC_INC")
   Call cls.SetValue(COL.C_ASSET_INC, "ASSET_INC")
   Call cls.SetValue(COL.C_ASSET_DEC, "ASSET_DEC")
   Call cls.SetValue(COL.C_DEPREC_FORWARD, "DEPREC_FORWARD")
   Call cls.SetValue(COL.C_DEPREC_VALUE, "DEPREC_VALUE")
   Call cls.SetValue(COL.C_DEPREC_ACCR, "DEPREC_ACCR")
   
   '    'Output
   For i = 0 To rowCount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.C_EQ_TYPE_NAME) = cls.GetValue(COL.C_EQ_TYPE_NAME)
      pData(COL.C_EQ_TYPE_CODE) = cls.GetValue(COL.C_EQ_TYPE_CODE)
      pData(COL.C_COUNT) = cls.GetValue(COL.C_COUNT)
      pData(COL.C_NEW_CNT) = cls.GetValue(COL.C_NEW_CNT)
      pData(COL.C_SOLD_CNT) = cls.GetValue(COL.C_SOLD_CNT)
      pData(COL.C_ASSET_VALUE) = Format_Money(cls.GetValue(COL.C_ASSET_VALUE))
      pData(COL.C_ASSET_DEC_INC) = Format_Money(cls.GetValue(COL.C_ASSET_DEC_INC))
      pData(COL.C_ASSET_INC) = Format_Money(cls.GetValue(COL.C_ASSET_INC))
      pData(COL.C_DEPREC_FORWARD) = Format_Money(cls.GetValue(COL.C_DEPREC_FORWARD))
      pData(COL.C_DEPREC_VALUE) = Format_Money(cls.GetValue(COL.C_DEPREC_VALUE))
      pData(COL.C_ASSET_DEC) = Format_Money(cls.GetValue(COL.C_ASSET_DEC))
      pData(COL.C_DEPREC_ACCR) = Format_Money(cls.GetValue(COL.C_DEPREC_ACCR))
      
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
   Dim strPrint As String
   Dim pCol() As Long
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
   Dim sum31 As Double
   Dim sum4 As Double
   Dim sum5 As Double
   Dim sum6 As Double
   Dim sum61 As Double
   Dim sum7 As Double
   Dim sum8 As Double
   Dim sumNewCnt As Long
   Dim sumSoldCnt As Long
   Dim tmp As String

   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "!0|^13|^4|^6|^6|^6|^9|^8|^8|^10|^10|^9|^8|^10|^!9;"
   DETAIL_FORMAT = "!0|<13|^4|>6|>6|>6|>9|>8|>8|>10|>10|>9|>8|>10|>!9;"
   DETAIL_FORMAT_ADJ = "0|0.97|0|0|0|0|0|0|0|0|0|0|0|0|0"

   With mVsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mVsp.PageWidth
      m_LWidth = m_PWidth - mVsp.MarginLeft - mVsp.MarginRight
      
      '/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 2
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      count = 1
    
      .TableBorder = tbAll
      .FontBold = False

      '=======================================
        
      blnLastRecord = False
        
      For i = 1 To mCArray.ItemCount
         Asum = CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE))) + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC_INC)))
         Dsum = CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD))) + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE))) - CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_ACCR)))
         Tsum = Asum - Dsum
         sum1 = sum1 + CDbl(mCArray(i, COL.C_COUNT))
         sumNewCnt = sumNewCnt + CDbl(mCArray(i, COL.C_NEW_CNT))
         sumSoldCnt = sumSoldCnt + CDbl(mCArray(i, COL.C_SOLD_CNT))
         sum2 = sum2 + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE)))
         sum3 = sum3 + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_INC)))
         sum31 = sum31 + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC)))
         sum4 = sum4 + Asum
         sum5 = sum5 + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD)))
         sum6 = sum6 + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE)))
         sum61 = sum61 + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_ACCR)))
         sum7 = sum7 + Dsum
         sum8 = sum8 + Tsum
            
'         If mCArray(i, COL.C_ASSET_VALUE) = "-" Then mCArray(i, COL.C_ASSET_VALUE) = ""
'         If mCArray(i, COL.C_ASSET_DEC_INC) = "-" Then mCArray(i, COL.C_ASSET_DEC_INC) = ""
'         If mCArray(i, COL.C_DEPREC_FORWARD) = "-" Then mCArray(i, COL.C_DEPREC_FORWARD) = ""
'         If mCArray(i, COL.C_DEPREC_VALUE) = "-" Then mCArray(i, COL.C_DEPREC_VALUE) = ""
'         If mCArray(i, COL.C_DEPREC_ACCR) = "-" Then mCArray(i, COL.C_DEPREC_ACCR) = ""
            
         strPrint = "|" & _
            mCArray(i, COL.C_EQ_TYPE_NAME) & "|" & mCArray(i, COL.C_EQ_TYPE_CODE) & "|" & _
            Format_Money(mCArray(i, COL.C_COUNT), 0) & "|" & Format_Money(mCArray(i, COL.C_NEW_CNT), 0) & "|" & Format_Money(mCArray(i, COL.C_SOLD_CNT), 0) & "|" & _
            mCArray(i, COL.C_ASSET_VALUE) & "|" & mCArray(i, COL.C_ASSET_INC) & "|" & mCArray(i, COL.C_ASSET_DEC) & "|" & _
            Format_Money(CStr(Asum)) & "|" & mCArray(i, COL.C_DEPREC_FORWARD) & "|" & mCArray(i, COL.C_DEPREC_VALUE) & "|" & _
            mCArray(i, COL.C_DEPREC_ACCR) & "|" & Format_Money(CStr(Dsum)) & "|" & Format_Money(CStr(Tsum)) & "|" & "|;"
            
                        
         Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), DETAIL_FORMAT_ADJ)
         check = i
         
      Next i
         
      tmp = "-"
      If sum1 <> 0 Then tmp = Format_Number(sum1, 0)
      strPrint = "||รวม|" & tmp & "|" & IIf(sumNewCnt = 0, "-", Format_Number(sumNewCnt, 0)) & "|" & IIf(sumSoldCnt = 0, "-", Format_Number(sumSoldCnt, 0)) & "|" & _
         Format_Money(CStr(sum2)) & "|" & Format_Money(CStr(sum3)) & "|" & Format_Money(CStr(sum31)) & "|" & _
         Format_Money(CStr(sum4)) & "|" & Format_Money(CStr(sum5)) & "|" & _
         Format_Money(CStr(sum6)) & "|" & Format_Money(CStr(sum61)) & "|" & _
         Format_Money(CStr(sum7)) & "|" & Format_Money(CStr(sum8)) & "|;"
                              
      Call .AddTable_MAdj("!0|^0|^17|>6|>6|>6|>9|>8|>8|>10|>10|>9|>8|>10|>!9;", strPrint, pCol(), "")

      blnLastRecord = True
      
      .EndDoc
      Call PrintOverlayPageNo(mVsp)
      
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
   
   mVsp.CancelPrintFile = mVsp.SaveFile And Not blnLastRecord
   
   Call PrintFooterGlobal(mVsp, SCREEN_ID)
   
   mVsp.CancelPrintFile = False
   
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
   Dim pCol() As Long
   Dim strFormat As String
   
   Dim blnHaveData As Boolean
   
   With mVsp
   
      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP

      Call .AddTable("^100|;", "", TITLE_NAME & "|;", pCol())
      strTmp = "|ปีงบประมาณ " & mParam("BUDGET_YEAR")
      If mParam("MONTH_FROM") <> "" Then
         strTmp = strTmp & " เดือน " & LongMonthTH(mParam("MONTH_FROM"))
         If mParam("MONTH_TO") <> "" And mParam("MONTH_TO") <> mParam("MONTH_FROM") Then
            strTmp = strTmp & " - " & LongMonthTH(mParam("MONTH_TO"))
         End If
      End If
         
      .StartTable
      Call .AddTable("^25|^47|>28|;", "", strTmp & "|วันที่พิมพ์ " & GetServerUserDate(True) & ";", pCol())
      Call .TableCell(False, tcFontBold, 1, 3)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
      
      If mParam("TEXT_OPT1") <> "" Then
         strTmp = "ประเภทเครื่องจักร : " & mParam("TEXT_OPT1")
      ElseIf mParam("TEXT_OPT2") <> "" Then
      strTmp = "ประเภทเครื่องจักร : " & mParam("TEXT_OPT2")
       ElseIf mParam("TEXT_OPT3") <> "" Then
      strTmp = "ประเภทเครื่องจักร : " & mParam("TEXT_OPT3")
      End If
   
      
      Call .AddTable("^100|;", "", strTmp & "|;", pCol())
       
      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      blnHaveData = False
      strTmp = "เงื่อนไข :  " 'ปีงบประมาณ " & mParam("BUDGET_YEAR")
      
      If mParam("ORG_TASK") <> "" Then
         
         Select Case mParam("ORG_TASK")
            Case "C"
               strTmp = strTmp & "ประเภทงาน งานก่อสร้าง"
            Case "M"
               strTmp = strTmp & "ประเภทงาน งานบำรุง"
            Case "S"
               strTmp = strTmp & "ประเภทงาน งานสนับสนุน"
         End Select

         blnHaveData = True
      End If
            
      If mParam("EQ_TYPE_CODE_FROM") <> "" Then
          If mParam("EQ_TYPE_CODE_FROM") = mParam("EQ_TYPE_CODE_TO") Then
             strTmp = strTmp & IIf(blnHaveData, ", ", "")
             strTmp = strTmp & "รหัสประเภทเครื่องจักรกล " & mParam("EQ_TYPE_CODE_FROM") & " : " & mParam("TEXT_FROM")
          Else
              strTmp = strTmp & IIf(blnHaveData, ", ", "")
             strTmp = strTmp & "รหัสประเภทเครื่องจักรกล " & mParam("EQ_TYPE_CODE_FROM") & " ถึง " & mParam("EQ_TYPE_CODE_TO")
          End If
          
     
      End If
      strTmp = strTmp & "|;"

      Call .AddTable("<100|;", "", strTmp, pCol())
      
      If check <> mCArray.ItemCount Or mCArray.ItemCount = 0 Then Call PrintHeader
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

   Dim pCol() As Long
   Dim tbdTemp As TableBorderSettings
   Dim strPrint  As String
   Dim sTableHead As String

   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mVsp
      mVsp.FontName = G_FONTNAMEHEADER
      mVsp.FontSize = G_FONTSIZEHEADER - 2
      mVsp.FontBold = True
      tbdTemp = mVsp.TableBorder
      mVsp.TableBorder = tbColumns
      
      Call DrawLineHorizonSpecial(mVsp, pCol(), COLUMN_FORMAT, 1, 15)
      strPrint = "|รายละเอียด|รหัส|จำนวน|จำนวน|จำนวน|ทรัพย์สินยกมา|ทรัพย์สินเพิ่ม|ทรัพย์สินลด|รวมทรัพย์สิน|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ทรัพย์สินสุทธิ"
      Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
      
      strPrint = "|เครื่องจักรกล||คัน/เครื่อง|รับเพิ่ม|ขาย|"
      If sFirst_date <> "" Then
         strPrint = strPrint & sFirst_date & "|"
         Else: strPrint = strPrint & "|"
      End If
      If mParam("MONTH_FROM") = "" Then
         strPrint = strPrint & "ระหว่างปี|ระหว่างปี|"
         Else: strPrint = strPrint & "ระหว่างเดือน|ระหว่างเดือน|"
      End If
      If sLast_date <> "" Then
         strPrint = strPrint & "ณ " & sLast_date & "|"
         Else: strPrint = strPrint & "|"
      End If
      strPrint = strPrint & "สะสมยกมา|"
      If mParam("MONTH_FROM") <> "" Then
         strPrint = strPrint & "เดือน " & ShortMonthTH(mParam("MONTH_FROM")) & IIf(mParam("MONTH_TO") <> mParam("MONTH_FROM"), "-" & ShortMonthTH(mParam("MONTH_TO")), "") & "|"
         Else: strPrint = strPrint & "ปี " & mParam("BUDGET_YEAR") & "|"
      End If
      strPrint = strPrint & "ลดลงจาก|"
      If sLast_date <> "" Then
         strPrint = strPrint & "สะสม ณ " & "|"
         Else: strPrint = strPrint & "|"
      End If
      If sLast_date <> "" Then
         strPrint = strPrint & "ณ " & sLast_date & "|"
         Else: strPrint = strPrint & "|"
      End If
               
      Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
      
      strPrint = "||||คัน/เครื่อง|คัน/เครื่อง|||||"
      If sFirst_date <> "" Then
         strPrint = strPrint & sFirst_date & "|"
         Else: strPrint = strPrint & "|"
      End If
      strPrint = strPrint & "|การขาย|" & sLast_date & "|"
      Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
      Call DrawLineHorizonSpecial(mVsp, pCol(), COLUMN_FORMAT, 1, 15)
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


