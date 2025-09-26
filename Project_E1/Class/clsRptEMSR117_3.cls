VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR117_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptEMSR117"
Private Const SCREEN_ID = "EMSR117"
Private Const TITLE_NAME = "ค่าเสื่อมราคาเครื่องจักร ประจำปีงบประมาณ "
Private Const TITLE_NAME2 = "เครื่องจักรกลประเภท "
Private Const C_ORIENTATION = orLandscape

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1

Private Const NEW_LINE = ";" 'New Line Symbol VSP

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT As String
Private SUMTOTAL_FORMAT As String

Private EXPORT_COLUMN_FORMAT  As String
Private EXPORT_DETAIL_FORMAT As String
Private EXPORT_TOTAL_FORMAT As String

Private mCArray As CgrdArray
Private mExcel As Object

Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long

Private sFirst_date As String
Private sLast_date As String
Private moldOrgCode As String
Private FlagLastrow As Boolean
Private mYear  As String
Private mMonth  As String
Private mHeaderTableCondition  As String
Private mFlagChangeGroup As Boolean
Private Row_id As Long
Private sum() As Double
Private sum_all() As Double
Private mOrgCondition As String

Private mCol() As Long

Private seq As Long

Dim check As Double
Dim RowCount As Long
Dim tmpi As Long
Dim tmphead As String

Private Enum SUM_INX
   S_ASSET_VAL
   S_ASSET_INC
   S_ASSET_DEC
   S_ASSET_NET_VAL
   S_DEPREC_FOWARD
   S_DEPREC_VAL
   S_DEPREC_ACCR
   S_TOTAL
   S_DOH_COUNT
   S_COUNT
End Enum

Private Enum COL
   C_EQUIP_FLAG
   C_EQ_TYPE_NAME
   C_EQ_TYPE_CODE
   C_RECEIPT_YEAR
   C_ECO_LIFE_DOH
   C_ORG_CODE
   C_ORG_FULLCODE
   C_ORG_NAME
   C_ASSET_VALUE
   C_ASSET_DEC_INC
   C_ASSET_INC
   C_ASSET_DEC
   C_DEPREC_FORWARD
   C_DEPREC_VALUE
   C_REMARK
   C_RECEIPT_DATE
   C_DISPOSAL_DATE
   C_DOH_NO
   C_RENT_GROUP_CODE
   C_RENT_GROUP_NAME
   C_RENT_GROUP_DESC
   count
End Enum

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    
    mblnPrintHeader = True
    mblnNewPage = True
    
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Call ClearParam
   Set mCArray = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    
    Call mParam.Add(varItem, strName)
    
BEFORE_EXIT:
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
    
BEFORE_EXIT:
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
    
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   
   Set mExcel = RHS
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   clsReport_ExcelPrint = False
   
   If mExcel Is Nothing Then GoTo BEFORE_EXIT
   If Not ExcelPrint(Errcode) Then GoTo BEFORE_EXIT
   
   clsReport_ExcelPrint = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   ExcelPrint = False
   
   ExcelPrint = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   
   Set mVSP = RHS
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   clsReport_Previews = False
   
   If mVSP Is Nothing Then GoTo BEFORE_EXIT
   If Not Previews(Errcode) Then GoTo BEFORE_EXIT
   
   clsReport_Previews = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   clsReport_Prints = False
   
   If mVSP Is Nothing Then GoTo BEFORE_EXIT
   If Not Prints(Errcode) Then GoTo BEFORE_EXIT
   
   clsReport_Prints = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   Previews = False
   
   Set mCArray = New CgrdArray
   
   'If Not Operate(True, errcode) Then
   If Not PrintDetail Then GoTo BEFORE_EXIT
   
   Previews = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   Prints = False
   
   If Not PrintDetail Then GoTo BEFORE_EXIT
   
   Prints = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   mVSP.CancelPrintFile = mVSP.SaveFile And Not FlagLastrow

   Call PrintFooterGlobal(mVSP, SCREEN_ID)
   
   mVSP.CancelPrintFile = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strtype As String
   Dim strDate As String
   Dim mOrgtask As String
   Dim sCondition As String
   
   Dim printData As String
   Dim exportData As String
   
   C_HEAD_FILE_FORMAT = "<24|^53|>23" & NEW_LINE
   
   With mVSP
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
      
      If mParam("RENT_COND_CODE") = g_REND_TYPE Then
         strtype = frmEMSS126.optIn.Caption
      ElseIf mParam("RENT_COND_CODE") = g_SUPPORT_TYPE Then
         strtype = frmEMSS126.optOut.Caption
      End If
      
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      .FontName = G_FONTNAMETOP
           
      strDate = GetServerUserDate(True)
      mOrgtask = ""
      If mParam("ORG_TASK_NAME") <> "" Then
         mOrgtask = "   ประเภทงาน : " & mParam("ORG_TASK_NAME")
      End If
      
      sCondition = "เงื่อนไข: "
             
      If mParam("BUDGET_EQUIP_TYPE") = "F" Then
         sCondition = sCondition & "ประเภทเงินเครื่องจักรกล งานเงินทุนหมุนเวียน"
      ElseIf mParam("BUDGET_EQUIP_TYPE") = "B" Then
         sCondition = sCondition & "ประเภทเงินเครื่องจักรกล นอกเงินทุนหมุนเวียน"
      Else
         sCondition = sCondition & "ประเภทเงินเครื่องจักรกล ทั้งหมด"
      End If
           
      .FontSize = G_FONTSIZETOP
      
      exportData = TITLE_NAME & mYear & "|" & NEW_LINE
      printData = "|" & exportData
      
      .ForceExportData = False
      .ForcePrintData = True
      
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", printData, mCol(), , , , , , True)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2)
      .EndTable
      
      .ForceExportData = True
      .ForcePrintData = False
      
      Call .AddTable("<100|" & NEW_LINE, "", exportData, mCol())
      Call .FreeLine
      
      .ForcePrintData = True
      
      printData = "|" & TITLE_NAME2 & " : " & strtype & mOrgtask & "|" & "วันที่พิมพ์ : " & strDate & NEW_LINE
           
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", printData, mCol, , , , , False, True)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2)
      .EndTable
      
      printData = "|" & "ศูนย์เครื่องจักรกล : " & mOrgCondition & "|" & NEW_LINE
      
      .ForceExportData = False
      
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", printData, mCol())
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2)
      .EndTable
        
      .ForceExportData = True
        
      'Call .TableCell(16, tcFontSize, 1, 2)
      'Call .TableCell(14, tcFontSize, 1, 3)
          
      .FontSize = G_FONTSIZEDETAIL
      
      printData = sCondition & "||" & NEW_LINE
      
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", printData, mCol, , , , , , True)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2)
      .EndTable

      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

      .CancelPrintFile = False
      
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle

   Dim tbdTemp As TableBorderSettings
   
   Dim printData As String
   Dim exportData As String
   
   With mVSP
   
      If Not mblnPrintHeader Then Exit Sub
   
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDHEADER
      tbdTemp = mVSP.TableBorder
   
'   mVSP.TableBorder = tbNone
'   printData = "เงื่อนไข : " & mRentCondition & "|;"
'   Call mVSP.AddTable("<100|;", "", printData, mCol(), , , , , False)
   
      .TableBorder = tbColumns
      Call DrawLineHorizonSpecial(mVSP, mCol, COLUMN_FORMAT, 1, 16)
      
      printData = "|ลำ|หมายเลข|หน่วย|อายุ|ทรัพย์สินยกมา|ทรัพย์สิน|ทรัพย์สินลด|รวมทรัพย์สิน|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ทรัพย์สินสุทธิ|วันที่ได้มา|วันที่จำหน่าย|หมายเหตุ" & NEW_LINE
      exportData = "ศูนย์" & printData
      
      .ForceExportData = False
      .ForcePrintData = True
      
      Call .AddTable(COLUMN_FORMAT, "", printData, mCol(), , , , , False)
      
      .ForceExportData = True
      .ForcePrintData = False
      
      Call .AddTable(EXPORT_COLUMN_FORMAT, "", exportData, mCol())
      
      printData = "|ดับ|เครื่องจักรกล|งาน|การ|" & sFirst_date
      printData = printData & "|เพิ่ม|ระหว่างปี|ณ "
      printData = printData & "|ยกมา|ปี " & mYear & "|สะสม ณ |ณ "
      printData = printData & "|||" & NEW_LINE
      exportData = "เครื่องจักรกล" & printData
      
      .ForceExportData = False
      .ForcePrintData = True
      
      Call .AddTable(COLUMN_FORMAT, "", printData, mCol(), , , , , False)
      
      .ForceExportData = True
      .ForcePrintData = False
      
      Call .AddTable(EXPORT_COLUMN_FORMAT, "", exportData, mCol())
      
      printData = "|ที่|||ใช้งาน||ระหว่างปี||" & sLast_date & "|"
      printData = printData & sFirst_date & "||"
      printData = printData & sLast_date & "|" & sLast_date & "|||" & NEW_LINE
      exportData = printData
      
      .ForceExportData = False
      .ForcePrintData = True
      
      Call .AddTable(COLUMN_FORMAT, "", printData, mCol(), , , , , False)
      
      .ForceExportData = True
      .ForcePrintData = False
      
      Call .AddTable(EXPORT_COLUMN_FORMAT, "", exportData, mCol())
      
      .ForcePrintData = True
      
      Call DrawLineHorizonSpecial(mVSP, mCol, COLUMN_FORMAT, 1, 16)
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim RowCount As Long

GetData = False

   
   Set mCArray = New CgrdArray
   Call mCArray.init(COL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If mParam("MONTH") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "MONTH", mParam("MONTH")) Then GoTo BEFORE_EXIT
      mMonth = " เดือน " & LongMonthTH(val(mParam("MONTH")))
      mHeaderTableCondition = "เดือน"
   Else
      mHeaderTableCondition = "ปี"
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", "") Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_FROM", mParam("MONTH")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_TO", mParam("MONTH")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_FULLCODE_FROM", mParam("ORG_FULLCODE_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_FULLCODE_TO", mParam("ORG_FULLCODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIPT_DATE_FROM", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIPT_DATE_TO", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_COND_CODE", mParam("RENT_COND_CODE")) Then GoTo BEFORE_EXIT

   If Not gAccImplementFlag Then
      If Not CallService(gSaSc, "E1_RepEMSR102_3", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   Else
      If Not CallService(gSaSc, "A4_RepACCR402", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   End If

'   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   sFirst_date = Internal2THShortDate(SASDGetValue(gSaSc, rcode, "FIRST_DATE"))
   sLast_date = Internal2THShortDate(SASDGetValue(gSaSc, rcode, "LAST_DATE"))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, RowCount, COL.count, rcode)
   Call cls.SetValue(COL.C_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(COL.C_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(COL.C_EQUIP_FLAG, "EQUIP_FLAG")
   Call cls.SetValue(COL.C_RECEIPT_YEAR, "RECEIPT_YEAR")
   Call cls.SetValue(COL.C_ECO_LIFE_DOH, "ECO_LIFE_DOH")
   Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.C_ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.C_ASSET_VALUE, "ASSET_VALUE")
   Call cls.SetValue(COL.C_ASSET_DEC_INC, "ASSET_DEC_INC")
   Call cls.SetValue(COL.C_ASSET_INC, "ASSET_INC")
   Call cls.SetValue(COL.C_ASSET_DEC, "ASSET_DEC")
   Call cls.SetValue(COL.C_DEPREC_FORWARD, "DEPREC_FORWARD")
   Call cls.SetValue(COL.C_DEPREC_VALUE, "DEPREC_VALUE")
   Call cls.SetValue(COL.C_REMARK, "REMARK")
   Call cls.SetValue(COL.C_RECEIPT_DATE, "RECEIPT_DATE")
   Call cls.SetValue(COL.C_DISPOSAL_DATE, "DISPOSAL_DATE")
   Call cls.SetValue(COL.C_DOH_NO, "DOH_NO")
   Call cls.SetValue(COL.C_RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(COL.C_RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")


'    'Output
   For i = 0 To RowCount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.C_DOH_NO) = Format_MachineEx(cls.GetValue(COL.C_DOH_NO))
      pData(COL.C_EQ_TYPE_NAME) = cls.GetValue(COL.C_EQ_TYPE_NAME)
      pData(COL.C_EQ_TYPE_CODE) = cls.GetValue(COL.C_EQ_TYPE_CODE)
      pData(COL.C_EQUIP_FLAG) = cls.GetValue(COL.C_EQUIP_FLAG)
      pData(COL.C_RECEIPT_YEAR) = cls.GetValue(COL.C_RECEIPT_YEAR)
      pData(COL.C_ECO_LIFE_DOH) = cls.GetValue(COL.C_ECO_LIFE_DOH)
      pData(COL.C_ORG_CODE) = cls.GetValue(COL.C_ORG_CODE)
      pData(COL.C_ORG_FULLCODE) = Format_Org(cls.GetValue(COL.C_ORG_FULLCODE))
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)
      pData(COL.C_RECEIPT_DATE) = cls.GetValue(COL.C_RECEIPT_DATE)
      pData(COL.C_DISPOSAL_DATE) = cls.GetValue(COL.C_DISPOSAL_DATE)
      pData(COL.C_ASSET_VALUE) = Format_Money(cls.GetValue(COL.C_ASSET_VALUE))
      pData(COL.C_ASSET_DEC_INC) = Format_Money(cls.GetValue(COL.C_ASSET_DEC_INC))
      pData(COL.C_ASSET_INC) = Format_Money(cls.GetValue(COL.C_ASSET_INC))
      pData(COL.C_ASSET_DEC) = Format_Money(cls.GetValue(COL.C_ASSET_DEC))
      pData(COL.C_DEPREC_FORWARD) = Format_Money(cls.GetValue(COL.C_DEPREC_FORWARD))
      pData(COL.C_DEPREC_VALUE) = Format_Money(cls.GetValue(COL.C_DEPREC_VALUE))
      pData(COL.C_RENT_GROUP_CODE) = cls.GetValue(COL.C_RENT_GROUP_CODE)
      pData(COL.C_RENT_GROUP_NAME) = cls.GetValue(COL.C_RENT_GROUP_NAME)
      
      pData(COL.C_RENT_GROUP_DESC) = pData(COL.C_EQ_TYPE_CODE) & "-" & pData(COL.C_RENT_GROUP_CODE)
      
      mCArray.Add pData
   Next i

   moldOrgCode = mCArray(1, COL.C_ORG_FULLCODE)
   mOrgCondition = "[" & mCArray(1, COL.C_ORG_FULLCODE) & "] " & mCArray(1, COL.C_ORG_NAME)
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function GetStrPrint(i As Long) As String
On Error GoTo ErrHandle
Dim strprint  As String
    
Dim Asum As Double
Dim Dsum As Double
Dim Tsum As Double
   
   Asum = CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE))) + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC_INC)))
   Dsum = CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD))) + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE)))
   Tsum = Asum - Dsum
   
   strprint = "|"
   If mCArray(i, COL.C_EQUIP_FLAG) = "E" Then
      strprint = strprint & seq & "|" & mCArray(i, COL.C_DOH_NO) & "|"
   Else
      seq = seq - 1
      sum(SUM_INX.S_DOH_COUNT) = sum(SUM_INX.S_DOH_COUNT) - 1
      strprint = strprint & "|" & "ปรับปรุงสภาพ|"
   End If
   If mCArray(i, COL.C_EQUIP_FLAG) = "E" And mCArray(i, COL.C_DISPOSAL_DATE) <> "" Then
      'count2 = count2 + 1
   End If

'   strprint = strprint & mCArray(i, COL.C_RECEIPT_YEAR) & "|"
   strprint = strprint & mCArray(i, COL.C_ORG_CODE) & "|" & mCArray(i, COL.C_ECO_LIFE_DOH) & "|"
   strprint = strprint & mCArray(i, COL.C_ASSET_VALUE) & "|" & mCArray(i, COL.C_ASSET_INC) & "|"
   strprint = strprint & mCArray(i, COL.C_ASSET_DEC) & "|"

   If CStr(Asum) = "0" Then
   strprint = strprint & "|"
   Else
   strprint = strprint & Format_Money(CStr(Asum)) & "|"
   End If

   strprint = strprint & mCArray(i, COL.C_DEPREC_FORWARD) & "|" & mCArray(i, COL.C_DEPREC_VALUE) & "|"

   If CStr(Dsum) = "0" Then
   strprint = strprint & "|"
   Else
   strprint = strprint & Format_Money(CStr(Dsum)) & "|"
   End If

   If CStr(Tsum) = "0" Then
   strprint = strprint & "|"
   Else
   strprint = strprint & Format_Money(CStr(Tsum)) & "|"
   End If

 If mCArray(i, COL.C_RECEIPT_DATE) <> "" Then
      strprint = strprint & Internal2THShortDate(mCArray(i, COL.C_RECEIPT_DATE)) & "|"
   Else
      strprint = strprint & "|"
   End If
   
   If mCArray(i, COL.C_DISPOSAL_DATE) <> "" Then
      strprint = strprint & Internal2THShortDate(mCArray(i, COL.C_DISPOSAL_DATE)) & "|"
   Else
      strprint = strprint & "|"
   End If
   
   strprint = strprint & mCArray(i, COL.C_REMARK) & "|" & NEW_LINE
        
   GetStrPrint = strprint
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetStrPrint")
   Err.Raise gErrhandler.LastErrNo, "GetStrPrint", gErrhandler.LastErrMsg
End Function

Private Function PrintDetail() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long
   Dim printData As String
   Dim exportData As String
   
   Dim tmpDate As String
   Dim strDate As String
   Dim oldReqname As String
   Dim oldOrgCode As String
   Dim txtHi As Double
   
   Dim Asum As Double
   Dim Dsum As Double
   Dim Tsum As Double

   C_HEAD_FILE_FORMAT = "^0|^100|^0" & NEW_LINE
   
   COLUMN_FORMAT = "!0|^3.5|^7|^4.5|^4|^8|^6|^6|^8|^8|^8|^8|^9|^7|^7|^!6" & NEW_LINE
   DETAIL_FORMAT = "!0|^3.5|<7|^4.5|^4|>8|>6|>6|>8|>8|>8|>8|>9|^7|^7|<!6" & NEW_LINE
   SUMTOTAL_FORMAT = "!0|>19|>8|>6|>6|>8|>8|>8|>8|>9|^7|^7|<!6" & NEW_LINE
   
   EXPORT_COLUMN_FORMAT = "<7|^3|^7|^4|^4|^8|^6|^6|^7|^7|^7|^7|^7|^7|^7|^!6" & NEW_LINE
   EXPORT_DETAIL_FORMAT = "<7|^3|<7|^4|^4|>8|>6|>6|>7|>7|>7|>7|>7|^7|^7|<!6" & NEW_LINE
   EXPORT_TOTAL_FORMAT = EXPORT_DETAIL_FORMAT
      
   mYear = mParam("BUDGET_YEAR")
   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT - 230
      .MarginRight = G_MARGINRIGHT - 230
      
      m_PWidth = mVSP.PageWidth
      m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
      ReDim sum(0 To SUM_INX.S_COUNT) As Double
      ReDim sum_all(0 To SUM_INX.S_COUNT) As Double
         
      Call GetData(0)
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
         
         .newlineSymbol = NEW_LINE
         .TableSep = "|" & NEW_LINE
         
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 12 'G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         .FontBold = False
      '=======================================
         FlagLastrow = False
         
         seq = 1
         For i = 1 To mCArray.ItemCount
            Row_id = i
            If i = 1 Then
               ReDim sum(0 To SUM_INX.S_COUNT) As Double
               mOrgCondition = "[" & mCArray(i, COL.C_ORG_FULLCODE) & "] " & mCArray(i, COL.C_ORG_NAME)
               oldOrgCode = mCArray(i, COL.C_ORG_FULLCODE)
            End If
            
            If oldOrgCode <> mCArray(i, COL.C_ORG_FULLCODE) And i > 1 Then
'               mOrgCondition = "[" & mCArray(i, COL.C_ORG_FULLCODE) & "] " & mCArray(i, COL.C_ORG_NAME)
'               oldOrgCode = mCArray(i, COL.C_ORG_FULLCODE)
               mFlagChangeGroup = True
               Call PrintTotal
               
               mOrgCondition = "[" & mCArray(i, COL.C_ORG_FULLCODE) & "] " & mCArray(i, COL.C_ORG_NAME)
               oldOrgCode = mCArray(i, COL.C_ORG_FULLCODE)
               Call .NewPage
               moldOrgCode = mCArray(i, COL.C_ORG_FULLCODE)
               
               For j = 0 To SUM_INX.S_COUNT
                  sum_all(j) = sum_all(j) + sum(j)
               Next j
               seq = 1
               ReDim sum(0 To SUM_INX.S_COUNT) As Double
            End If
            
            sum(SUM_INX.S_DOH_COUNT) = sum(SUM_INX.S_DOH_COUNT) + 1
            sum(SUM_INX.S_ASSET_VAL) = sum(SUM_INX.S_ASSET_VAL) + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE)))
'            sum(SUM_INX.S_ASSET_DEC_IN) = sum(SUM_INX.S_ASSET_DEC_IN) + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC_INC)))
            sum(SUM_INX.S_ASSET_INC) = sum(SUM_INX.S_ASSET_INC) + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_INC)))
            sum(SUM_INX.S_ASSET_DEC) = sum(SUM_INX.S_ASSET_DEC) + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC)))
            Asum = CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE))) + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC_INC)))
            sum(SUM_INX.S_ASSET_NET_VAL) = sum(SUM_INX.S_ASSET_NET_VAL) + Asum
            
            sum(SUM_INX.S_DEPREC_FOWARD) = sum(SUM_INX.S_DEPREC_FOWARD) + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD)))
            sum(SUM_INX.S_DEPREC_VAL) = sum(SUM_INX.S_DEPREC_VAL) + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE)))
            Dsum = CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD))) + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE)))
            sum(SUM_INX.S_DEPREC_ACCR) = sum(SUM_INX.S_DEPREC_ACCR) + Dsum
            
'            Tsum = sum(SUM_INX.S_ASSET_NET_VAL) - sum(SUM_INX.S_DEPREC_ACCR)
            Tsum = Asum - Dsum
            sum(SUM_INX.S_TOTAL) = sum(SUM_INX.S_TOTAL) + Tsum

            If mCArray(i, COL.C_ASSET_VALUE) = "-" Then mCArray(i, COL.C_ASSET_VALUE) = ""
            If mCArray(i, COL.C_ASSET_DEC_INC) = "-" Then mCArray(i, COL.C_ASSET_DEC_INC) = ""
            If mCArray(i, COL.C_DEPREC_FORWARD) = "-" Then mCArray(i, COL.C_DEPREC_FORWARD) = ""
            If mCArray(i, COL.C_DEPREC_VALUE) = "-" Then mCArray(i, COL.C_DEPREC_VALUE) = ""
            If mCArray(i, COL.C_ASSET_INC) = "-" Then mCArray(i, COL.C_ASSET_INC) = ""
            If mCArray(i, COL.C_ASSET_DEC) = "-" Then mCArray(i, COL.C_ASSET_DEC) = ""
            
            If i > 1 And i + 1 < mCArray.ItemCount Then
               
               If oldOrgCode <> mCArray(i + 1, COL.C_RENT_GROUP_DESC) Then
                  txtHi = 0
                  Call CheckNewPage(mVSP, DETAIL_FORMAT, GetStrPrint(i + 1))
               End If
            ElseIf i + 1 = mCArray.ItemCount Then
               txtHi = 0
               Call CalTable(mVSP, mCol, DETAIL_FORMAT, GetStrPrint(i + 1), txtHi)
               Call CheckNewPage(mVSP, DETAIL_FORMAT, GetStrPrint(i + 1))
            End If
            
            printData = GetStrPrint(i)
            exportData = mOrgCondition & printData
            
            .ForceExportData = False
            .ForcePrintData = True
            
            Call .AddTable_MAdj(DETAIL_FORMAT, printData, mCol(), "")
            
            .ForceExportData = True
            .ForcePrintData = False
            
            Call .AddTable(EXPORT_DETAIL_FORMAT, "", exportData, mCol())
            
            .ForcePrintData = True
            
            seq = seq + 1
            check = i
         Next i

         For j = 0 To SUM_INX.S_COUNT
            sum_all(j) = sum_all(j) + sum(j)
         Next j
         
         FlagLastrow = True
         
         Call PrintTotal
         
         .TableBorder = tbColumns
      .EndDoc
      Call PrintOverlayPageNo(mVSP)
      
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With
   
   PrintDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Function

Private Sub PrintTotal()
On Error GoTo ErrHandle

   Dim printData As String
   Dim exportData As String
   Dim tmpData As String
   
   Dim cRow As String
   Dim tmp As Boolean

   If FlagLastrow Then
      cRow = Row_id
   Else
      cRow = Row_id - 1
   End If
      
   With mVSP
      
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
     
      .TableBorder = tbAll
      tmp = .FontBold
      .FontBold = G_FONTBOLDDETAIL
      
      tmpData = "รวมศูนย์ฯ " & moldOrgCode & " มีเครื่องจักร " & Format_Number(sum(SUM_INX.S_DOH_COUNT), 0) & " เครื่อง/คัน" & "|"
      
      printData = FormatNumberEx(sum(SUM_INX.S_ASSET_VAL)) & "|"
      printData = printData & FormatNumberEx(sum(SUM_INX.S_ASSET_INC)) & "|"
      printData = printData & FormatNumberEx(sum(SUM_INX.S_ASSET_DEC)) & "|"
      printData = printData & FormatNumberEx(sum(SUM_INX.S_ASSET_NET_VAL)) & "|"
      printData = printData & FormatNumberEx(sum(SUM_INX.S_DEPREC_FOWARD)) & "|"
      printData = printData & FormatNumberEx(sum(SUM_INX.S_DEPREC_VAL)) & "|"
      printData = printData & FormatNumberEx(sum(SUM_INX.S_DEPREC_ACCR)) & "|"
      printData = printData & FormatNumberEx(sum(SUM_INX.S_TOTAL)) & "|||" & NEW_LINE
      
      exportData = tmpData & "||||" & printData
      printData = "|" & tmpData & printData
      
      .ForceExportData = False
      .ForcePrintData = True
      
      Call .AddTable(SUMTOTAL_FORMAT, "", printData, mCol(), , , , , , True)
      
      .ForceExportData = True
      .ForcePrintData = False
      
      Call .AddTable(EXPORT_TOTAL_FORMAT, "", exportData, mCol())
      
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
      
      .ForcePrintData = True
      
      If FlagLastrow Then
         tmpData = "รวมเครื่องจักรทั้งหมด " & Format_Number(sum_all(SUM_INX.S_DOH_COUNT), 0) & " เครื่อง/คัน |"
         
         printData = FormatNumberEx(sum_all(SUM_INX.S_ASSET_VAL)) & "|"
         printData = printData & FormatNumberEx(sum_all(SUM_INX.S_ASSET_INC)) & "|"
         printData = printData & FormatNumberEx(sum_all(SUM_INX.S_ASSET_DEC)) & "|"
         printData = printData & FormatNumberEx(sum_all(SUM_INX.S_ASSET_NET_VAL)) & "|"
         printData = printData & FormatNumberEx(sum_all(SUM_INX.S_DEPREC_FOWARD)) & "|"
         printData = printData & FormatNumberEx(sum_all(SUM_INX.S_DEPREC_VAL)) & "|"
         printData = printData & FormatNumberEx(sum_all(SUM_INX.S_DEPREC_ACCR)) & "|"
         printData = printData & FormatNumberEx(sum_all(SUM_INX.S_TOTAL)) & "|||" & NEW_LINE
         
         exportData = tmpData & "||||" & printData
         printData = "|" & tmpData & printData
         
         .ForceExportData = False
         .ForcePrintData = True
         
         Call .AddTable(SUMTOTAL_FORMAT, "", printData, mCol(), , , , , , True)
         
         .ForceExportData = True
         .ForcePrintData = False
         
         Call .AddTable(EXPORT_TOTAL_FORMAT, "", exportData, mCol())
      
         .ForcePrintData = True
         
         Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
      End If
          
      .FontBold = tmp
   
   End With
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub
