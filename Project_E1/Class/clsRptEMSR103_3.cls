VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR103_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport

Private Const MODULE_NAME = "clsRptEMSR103_3"
Private Const SCREEN_ID = "EMSR103"
Private Const TITLE_NAME = "รายงานสรุปค่าเสื่อมราคาเครื่องจักรกล"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String

Private mCArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Dim sTmp As String
Private sFirst_date As String
Private sLast_date As String

Private blnLastRecord As Boolean

Dim check As Double
Dim Rowcount As Long
Dim tmpi As Long
Dim tmphead As String

Private Enum COL
   C_EQ_TYPE_NAME
   C_EQ_TYPE_CODE
   C_COUNT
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
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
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
      If errCode = RET_DATA_NOT_FOUND Then
         mVSP.NewPage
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

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   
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
   Call mCArray.init(COL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_FROM", mParam("MONTH")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_TO", mParam("MONTH")) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", mParam("EQ_TYPE_CODE")) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", mParam("EQ_TYPE_CODE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK", mParam("ORG_TASK_CODE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_COND_CODE", mParam("RENT_COND_CODE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GROUP_BY", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", "F") Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A4_RepACCR414", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   sFirst_date = Internal2THShortDate(SASDGetValue(gSaSc, rcode, "FIRST_DATE"))
   sLast_date = Internal2THShortDate(SASDGetValue(gSaSc, rcode, "LAST_DATE"))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.C_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(COL.C_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(COL.C_COUNT, "COUNT")
   Call cls.SetValue(COL.C_ASSET_VALUE, "ASSET_VALUE")
   Call cls.SetValue(COL.C_ASSET_DEC_INC, "ASSET_DEC_INC")
   Call cls.SetValue(COL.C_ASSET_INC, "ASSET_INC")
   Call cls.SetValue(COL.C_ASSET_DEC, "ASSET_DEC")
   Call cls.SetValue(COL.C_DEPREC_FORWARD, "DEPREC_FORWARD")
   Call cls.SetValue(COL.C_DEPREC_VALUE, "DEPREC_VALUE")
   Call cls.SetValue(COL.C_DEPREC_ACCR, "DEPREC_ACCR")
   '    'Output
   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.C_EQ_TYPE_NAME) = cls.GetValue(COL.C_EQ_TYPE_NAME)
      pData(COL.C_EQ_TYPE_CODE) = cls.GetValue(COL.C_EQ_TYPE_CODE)
      pData(COL.C_COUNT) = cls.GetValue(COL.C_COUNT)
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
   Dim sum31 As Double
   Dim sum4 As Double
   Dim sum5 As Double
   Dim sum6 As Double
   Dim sum7 As Double
   Dim sum8 As Double
   Dim sum61 As Double
   Dim tmp As String

   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "!0|^15|^3|^6|^10|^10|^8|^10|^10|^9|^10|^10|^!9;"
   DETAIL_FORMAT = "!0|<15|^3|>6|>10|>10|>8|>10|>10|>9|>10|>10|>!9;"

   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mVSP.PageWidth
      m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
      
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
         Asum = CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE))) + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC_INC)))
         Dsum = CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD))) + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE))) - CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_ACCR)))
         Tsum = Asum - Dsum
         sum1 = sum1 + CDbl(mCArray(i, COL.C_COUNT))
         sum2 = sum2 + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE)))
         sum3 = sum3 + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_INC)))
         sum31 = sum31 + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC)))
         sum4 = sum4 + Asum
         sum5 = sum5 + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD)))
         sum6 = sum6 + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE)))
         sum61 = sum61 + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_ACCR)))
         sum7 = sum7 + Dsum
         sum8 = sum8 + Tsum
            
         If mCArray(i, COL.C_ASSET_VALUE) = "-" Then mCArray(i, COL.C_ASSET_VALUE) = ""
         If mCArray(i, COL.C_ASSET_DEC_INC) = "-" Then mCArray(i, COL.C_ASSET_DEC_INC) = ""
         If mCArray(i, COL.C_DEPREC_FORWARD) = "-" Then mCArray(i, COL.C_DEPREC_FORWARD) = ""
         If mCArray(i, COL.C_DEPREC_VALUE) = "-" Then mCArray(i, COL.C_DEPREC_VALUE) = ""
          If mCArray(i, COL.C_DEPREC_ACCR) = "-" Then mCArray(i, COL.C_DEPREC_ACCR) = ""
            
         strprint = "|" & _
            mCArray(i, COL.C_EQ_TYPE_NAME) & "|" & mCArray(i, COL.C_EQ_TYPE_CODE) & "|" & _
            mCArray(i, COL.C_COUNT) & "|" & _
            mCArray(i, COL.C_ASSET_VALUE) & "|" & mCArray(i, COL.C_ASSET_INC) & "|" & mCArray(i, COL.C_ASSET_DEC) & "|" & Format_Money(CStr(Asum)) & "|" & _
            mCArray(i, COL.C_DEPREC_FORWARD) & "|" & mCArray(i, COL.C_DEPREC_VALUE) & "|" & mCArray(i, COL.C_DEPREC_ACCR) & "|" & Format_Money(CStr(Dsum)) & "|" & _
            Format_Money(CStr(Tsum)) & "|" & "|;"

         Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "")
         check = i
      Next i
         
      tmp = "-"
      If sum1 <> 0 Then tmp = Format_Number(sum1, 0)
      strprint = "|รวม||" & tmp & "|" & _
         Format_Money(CStr(sum2)) & "|" & Format_Money(CStr(sum3)) & "|" & Format_Money(CStr(sum31)) & "|" & _
         Format_Money(CStr(sum4)) & "|" & Format_Money(CStr(sum5)) & "|" & _
         Format_Money(CStr(sum6)) & "|" & Format_Money(CStr(sum61)) & "|" & _
         Format_Money(CStr(sum7)) & "|" & Format_Money(CStr(sum8)) & "|;"
                              
      Call .AddTable_MAdj("!0|^15|^3|>6|>10|>10|>8|>10|>10|>9|>10|>10|>!9;", strprint, pcol(), "")

      blnLastRecord = True
      
      .EndDoc
      Call PrintOverlayPageNo(mVSP)
      
      '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   
   mVSP.CancelPrintFile = mVSP.SaveFile And Not blnLastRecord
   
   Call PrintFooterGlobal(mVSP, SCREEN_ID)
   
   mVSP.CancelPrintFile = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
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
   Dim strformat As String
   
   Dim blnHaveData As Boolean
   
   With mVSP
   
      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP

      Call .AddTable("^100|;", "", "รายงานสรุปค่าเสื่อมราคาเครื่องจักรกล|;", pcol())
      strTmp = "|ปีงบประมาณ " & mParam("BUDGET_YEAR")
      If mParam("MONTH") <> "" Then
         strTmp = strTmp & " เดือน " & LongMonthTH(mParam("MONTH"))
         If mParam("MONTH") <> "" And mParam("MONTH") <> mParam("MONTH") Then
            strTmp = strTmp & " - " & LongMonthTH(mParam("MONTH_TO"))
         End If
      End If
         
      .StartTable
      Call .AddTable("^25|^47|>28|;", "", strTmp & "|วันที่พิมพ์ : " & GetServerUserDate(True) & ";", pcol())
      Call .TableCell(False, tcFontBold, 1, 3)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
      
         If mParam("TEXT_RENT") <> "" Then
         strTmp = "ประเภทเครื่องจักร : " & mParam("TEXT_RENT")
      ElseIf mParam("TEXT_SUPPORT") <> "" Then
      strTmp = "ประเภทเครื่องจักร : " & mParam("TEXT_SUPPORT")
      End If
   
      Call .AddTable("^100|;", "", strTmp & "|;", pcol())
      
       Call .AddTable("^100|;", "", "ประเภทเงินเครื่องจักรกล : " & mParam("TEXT_BUDGET") & "|;", pcol())

      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      blnHaveData = False
      strTmp = "เงื่อนไข :  " 'ปีงบประมาณ " & mParam("BUDGET_YEAR")
      
      If mParam("ORG_TASK_CODE") <> "" Then
         Select Case mParam("ORG_TASK_CODE")
            Case "C"
               strTmp = strTmp & "ประเภทงาน งานก่อสร้าง"
            Case "M"
               strTmp = strTmp & "ประเภทงาน งานบำรุง"
            Case "S"
               strTmp = strTmp & "ประเภทงาน งานสนับสนุน"
         End Select

         blnHaveData = True
      End If
            
'      If mParam("EQ_TYPE_CODE_FROM") <> "" Then
'         strTmp = strTmp & IIf(blnHaveData, ", ", "")
'         strTmp = strTmp & "รหัสประเภทเครื่องจักรกล " & mParam("EQ_TYPE_CODE_FROM") & " ถึง " & mParam("EQ_TYPE_CODE_TO")
'      End If
      strTmp = strTmp & "|;"

      Call .AddTable("<100|;", "", strTmp, pcol())
      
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

   Dim pcol() As Long
   Dim tbdTemp As TableBorderSettings
   Dim strprint  As String
   Dim sTableHead As String

   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mVSP
      mVSP.FontName = G_FONTNAMEHEADER
      mVSP.FontSize = G_FONTSIZEHEADER
      mVSP.FontBold = True
      tbdTemp = mVSP.TableBorder
      mVSP.TableBorder = tbColumns
      
      Call DrawLineHorizonSpecial(mVSP, pcol(), COLUMN_FORMAT, 1, 13)
      strprint = "|รายละเอียดเครื่องจักรกล|รหัส|จำนวน|ทรัพย์สินยกมา|ทรัพย์สินเพิ่ม|ทรัพย์สินลด|รวมทรัพย์สิน|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคาสะสม|ทรัพย์สินสุทธิ"
      Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
      
      strprint = "|||คัน/เครื่อง|"
      If sFirst_date <> "" Then
         strprint = strprint & sFirst_date & "|"
         Else: strprint = strprint & "|"
      End If
      If mParam("MONTH") = "" Then
         strprint = strprint & "ระหว่างปี|ระหว่างปี|"
         Else: strprint = strprint & "ระหว่างเดือน|ระหว่างเดือน|"
      End If
      If sLast_date <> "" Then
         strprint = strprint & "ณ " & sLast_date & "|"
         Else: strprint = strprint & "|"
      End If
      strprint = strprint & "สะสมยกมา|"
      If mParam("MONTH") <> "" Then
         strprint = strprint & "เดือน " & ShortMonthTH(mParam("MONTH")) & "|"
         Else: strprint = strprint & "ปี " & mParam("BUDGET_YEAR") & "|"
      End If
      strprint = strprint & "ลดลงจากการขาย|"
      If sLast_date <> "" Then
         strprint = strprint & "ณ " & sLast_date & "|"
         Else: strprint = strprint & "|"
      End If
      If sLast_date <> "" Then
         strprint = strprint & "ณ " & sLast_date & "|"
         Else: strprint = strprint & "|"
      End If
               
      Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
      
      strprint = "|||||||"
      If sFirst_date <> "" Then
         strprint = strprint & sFirst_date & "||"
         Else: strprint = strprint & "||"
      End If
      strprint = strprint & "|||"
      Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
      Call DrawLineHorizonSpecial(mVSP, pcol(), COLUMN_FORMAT, 1, 13)
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub






