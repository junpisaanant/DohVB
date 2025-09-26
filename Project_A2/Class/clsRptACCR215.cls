VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR215"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements clsReport

Private Const TITLE_NAME As String = "รายงานค่าเช่าเครื่องจักรกล ประจำปีงบประมาณ แยกตามรหัสงาน"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT As String
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1

Private mArray As CgrdArray

Private mExcel As Object
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private SCREEN_ID As String
Private MODULE_NAME As String
Dim strprint As String
Dim mCol() As Long

Private mRemainAmt As String

Private mBlnExportFileOnly As Boolean

Private Enum COL_215
   C_ORG_CODE
   C_ORG_NAME
   C_INV_W_AMT
   C_RV_W_AMT
   C_REMAIN_W_AMT
   C_INV_C_AMT
   C_RV_C_AMT
   C_REMAIN_C_AMT
   C_INV_V_AMT
   C_RV_V_AMT
   C_REMAIN_V_AMT
   C_INV_O_AMT
   C_RV_O_AMT
   C_REMAIN_O_AMT
   C_INV_S_AMT
   C_RV_S_AMT
   C_REMAIN_S_AMT
   C_TOT_INV_AMT
   C_TOT_RV_AMT
   C_TOT_REMAIN_AMT
   C_ORG_PARENT_CODE
   C_ORG_TASK_NAME
   C_ORG_TASK_CODE
   C_COUNT
End Enum

Private Sub Class_Initialize()
On Error GoTo ErrHandle

    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    mBlnExportFileOnly = True
    
    Set mArray = New CgrdArray
    
    Call mArray.Init(COL_215.C_COUNT)
    
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    Call mParam.Add(varItem, strName)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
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
    err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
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
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   Set mExcel = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   ExcelPrint = False

   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   If Not Operate(errcode) Then
      Previews = False
   Else
      Previews = True
   End If

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

      Call PrintFooterGlobal(mvsp, SCREEN_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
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
   Dim sHeader1 As String
   Dim sHeader2 As String
   Dim sHeader3 As String
   
   With mvsp
   
      If .CurrentPage > 1 Then GoTo BEFORE_EXIT


      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub

      ' ======= Default Report Head  ================

      .TableBorder = tbNone

      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP
      
       sHeader1 = TITLE_NAME
       sHeader2 = ""
       sHeader3 = ""
       Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<0|^100|>0;")
'        HEAD_FORMAT = "<0|^100|>0;"
'        strFormat = "|" & TITLE_NAME & "|"
'        Call mvsp.AddTable_MAdj(HEAD_FORMAT, strFormat, pcol, "")
        .FreeLine
        HEAD_FORMAT = "<10|<90|>0;"
        strFormat = "เงื่อนไข: |" & mParam("CONDITION_STRING") & "|"
        Call mvsp.AddTable_MAdj(HEAD_FORMAT, strFormat, pcol, "")
                      
        .FreeLine
      
      Call PrintHeader

      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold


   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim pcol() As Long
Dim tbdTemp As TableBorderSettings

Dim strAdj As String
Dim strFormat As String
Dim strprint As String

Dim i As Long

   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
   
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = True
      .TableBorder = tbAll
      
      tbdTemp = .TableBorder
      
      .StartTable
              
        strprint = "รหัสหน่วยงาน|ชื่อหน่วยงาน|แจ้งหนี้ W|รับเงิน W|คงเหลือ W|แจ้งหนี้ C|รับเงิน C|คงเหลือ C|แจ้งหนี้ V|รับเงิน V|คงเหลือ V|แจ้งหนี้ O|รับเงิน O|คงเหลือ O|แจ้งหนี้ S|รับเงิน S|คงเหลือ S|รวมแจ้งหนี้|รวมรับเงิน|รวมคงเหลือ"
        Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol, "")
            
      .EndTable

   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RowCount As Long
Dim pdata(0 To COL_215.C_COUNT) As String
Dim i As Long
Dim strprint As String
Dim pcol() As Long
Dim cls As clsPipeData

   Dim oldOrgParent As String
   Dim newOrgParent As String
   Dim oldOrgTask As String
   Dim oldOrgTaskCode As String
   Dim newOrgTask As String
   Dim hasBuildTask As String
   Dim orgTaskCode As String
   Dim pRenterType As String
   Dim pMonthFrom As String
   Dim pMonthTo As String
   Dim pRentYyyyMmFr As String
   Dim pRentYyyyMmTo As String
   Dim rentMonthType As String
   
    ' แจ้งหนี้
   Dim invoiceW As Double
   Dim invoiceC As Double
   Dim invoiceV As Double
   Dim invoiceO As Double
   Dim invoiceS As Double
   Dim invoiceVAT As Double
   
   Dim invTaskW As Double
   Dim invTaskC As Double
   Dim invTaskV As Double
   Dim invTaskO As Double
   Dim invTaskS As Double
   Dim invTaskVAT As Double
   
   Dim invBuildW As Double
   Dim invBuildC As Double
   Dim invBuildV As Double
   Dim invBuildO As Double
   Dim invBuildS As Double
   Dim invBuildVAT As Double
   
   Dim invCenterW As Double
   Dim invCenterC As Double
   Dim invCenterV As Double
   Dim invCenterO As Double
   Dim invCenterS As Double
   Dim invCenterVAT As Double
      
   ' รับเงิน
   Dim receiveW As Double
   Dim receiveC As Double
   Dim receiveV As Double
   Dim receiveO As Double
   Dim receiveS As Double
   Dim receiveVAT As Double
   
   Dim recTaskW As Double
   Dim recTaskC As Double
   Dim recTaskV As Double
   Dim recTaskO As Double
   Dim recTaskS As Double
   Dim recTaskVAT As Double
   
   Dim recBuildW As Double
   Dim recBuildC As Double
   Dim recBuildV As Double
   Dim recBuildO As Double
   Dim recBuildS As Double
   Dim recBuildVAT As Double
   
   Dim recCenterW As Double
   Dim recCenterC As Double
   Dim recCenterV As Double
   Dim recCenterO As Double
   Dim recCenterS As Double
   Dim recCenterVAT As Double
   
      ' คงเหลือ
   Dim remainW As Double
   Dim remainC As Double
   Dim remainV As Double
   Dim remainO As Double
   Dim remainS As Double
   Dim remainVAT As Double
   
   Dim remainTaskW As Double
   Dim remainTaskC As Double
   Dim remainTaskV As Double
   Dim remainTaskO As Double
   Dim remainTaskS As Double
   Dim remainTaskVAT As Double
   
   Dim remainBuildW As Double
   Dim remainBuildC As Double
   Dim remainBuildV As Double
   Dim remainBuildO As Double
   Dim remainBuildS As Double
   Dim remainBuildVAT As Double
   
   Dim remainCenterW As Double
   Dim remainCenterC As Double
   Dim remainCenterV As Double
   Dim remainCenterO As Double
   Dim remainCenterS As Double
   Dim remainCenterVAT As Double
   
   ' รวม
   Dim invoiceAmt As Double
   Dim receiveAmt As Double
   Dim remainAmt As Double
   
   Dim invTaskAmt As Double
   Dim recTaskAmt As Double
   Dim remainTaskAmt As Double
   
   Dim invBuildAmt As Double
   Dim recBuildAmt As Double
   Dim remainBuildAmt As Double
   
   Dim invCenterAmt As Double
   Dim recCenterAmt As Double
   Dim remainCenterAmt As Double
   
   ' รวมทั้งสิ้น
   Dim totalRemainW As Double
   Dim totalRemainC As Double
   Dim totalRemainV As Double
   Dim totalRemainO As Double
   Dim totalRemainS As Double
   Dim totalRemainVAT As Double
   Dim totalInvW As Double
   Dim totalInvC As Double
   Dim totalInvV As Double
   Dim totalInvO As Double
   Dim totalInvS As Double
   Dim totalInvVAT As Double
   Dim totalRvW As Double
   Dim totalRvC As Double
   Dim totalRvV As Double
   Dim totalRvO As Double
   Dim totalRvS As Double
   Dim totalRvVAT As Double
   Dim totalInvoice As Double
   Dim totalReceive As Double
   Dim totalRemain As Double
   Dim strCondition As String
   hasBuildTask = "N"
   
   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", mParam("ORG_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", mParam("ORG_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_FR", mParam("RCP_DATE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_TO", mParam("RCP_DATE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_MONTH_TYPE", mParam("RENT_MONTH_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YEAR_MONTH_FR", mParam("YEAR_MONTH_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YEAR_MONTH_TO", mParam("YEAR_MONTH_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", mParam("DOC_DATE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", mParam("DOC_DATE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", mParam("RENTER_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_FR", mParam("RENTER_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_TO", mParam("RENTER_CODE_TO")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_RepACCR215", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set mArray = New CgrdArray
   Call mArray.Init(COL_215.C_COUNT)

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL_215.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL_215.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL_215.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL_215.C_INV_W_AMT, "INV_W_AMT")
   Call cls.SetValue(COL_215.C_RV_W_AMT, "RV_W_AMT")
   Call cls.SetValue(COL_215.C_REMAIN_W_AMT, "REMAIN_W_AMT")
   Call cls.SetValue(COL_215.C_INV_C_AMT, "INV_C_AMT")
   Call cls.SetValue(COL_215.C_RV_C_AMT, "RV_C_AMT")
   Call cls.SetValue(COL_215.C_REMAIN_C_AMT, "REMAIN_C_AMT")
   Call cls.SetValue(COL_215.C_INV_V_AMT, "INV_V_AMT")
   Call cls.SetValue(COL_215.C_RV_V_AMT, "RV_V_AMT")
   Call cls.SetValue(COL_215.C_REMAIN_V_AMT, "REMAIN_V_AMT")
   Call cls.SetValue(COL_215.C_INV_O_AMT, "INV_O_AMT")
   Call cls.SetValue(COL_215.C_RV_O_AMT, "RV_O_AMT")
   Call cls.SetValue(COL_215.C_REMAIN_O_AMT, "REMAIN_O_AMT")
   Call cls.SetValue(COL_215.C_INV_S_AMT, "INV_S_AMT")
   Call cls.SetValue(COL_215.C_RV_S_AMT, "RV_S_AMT")
   Call cls.SetValue(COL_215.C_REMAIN_S_AMT, "REMAIN_S_AMT")
   Call cls.SetValue(COL_215.C_TOT_INV_AMT, "TOT_INV_AMT")
   Call cls.SetValue(COL_215.C_TOT_RV_AMT, "TOT_RV_AMT")
   Call cls.SetValue(COL_215.C_TOT_REMAIN_AMT, "TOT_REMAIN_AMT")
   Call cls.SetValue(COL_215.C_ORG_PARENT_CODE, "ORG_PARENT_CODE")
   Call cls.SetValue(COL_215.C_ORG_TASK_NAME, "ORG_TASK_NAME")
   Call cls.SetValue(COL_215.C_ORG_TASK_CODE, "ORG_TASK_CODE")
   oldOrgParent = ""
   newOrgParent = ""
   oldOrgTask = ""
   newOrgTask = ""
   invoiceW = 0
   invoiceC = 0
   invoiceV = 0
   invoiceO = 0
   invoiceS = 0
   invoiceVAT = 0
   invTaskW = 0
   invTaskC = 0
   invTaskV = 0
   invTaskO = 0
   invTaskS = 0
   invTaskVAT = 0
   
   receiveW = 0
   receiveC = 0
   receiveV = 0
   receiveO = 0
   receiveS = 0
   receiveVAT = 0
   recTaskW = 0
   recTaskC = 0
   recTaskV = 0
   recTaskO = 0
   recTaskS = 0
   recTaskVAT = 0
   
   remainW = 0
   remainC = 0
   remainV = 0
   remainO = 0
   remainS = 0
   remainVAT = 0
   remainTaskW = 0
   remainTaskC = 0
   remainTaskV = 0
   remainTaskO = 0
   remainTaskS = 0
   remainTaskVAT = 0
   
    invCenterW = 0
    invCenterC = 0
    invCenterV = 0
    invCenterO = 0
    invCenterS = 0
    invCenterVAT = 0
    
    recCenterW = 0
    recCenterC = 0
    recCenterV = 0
    recCenterO = 0
    recCenterS = 0
    recCenterVAT = 0
    
    remainCenterW = 0
    remainCenterC = 0
    remainCenterV = 0
    remainCenterO = 0
    remainCenterS = 0
    remainCenterVAT = 0
    
    invCenterAmt = 0
    recCenterAmt = 0
    remainCenterAmt = 0

   invoiceAmt = 0
   receiveAmt = 0
   remainAmt = 0
   invTaskAmt = 0
   recTaskAmt = 0
   remainTaskAmt = 0
   totalRemainW = 0
   totalRemainC = 0
   totalRemainV = 0
   totalRemainO = 0
   totalRemainS = 0
   totalRemainVAT = 0
   totalInvW = 0
   totalInvC = 0
   totalInvV = 0
   totalInvO = 0
   totalInvS = 0
   totalInvVAT = 0
   totalRvW = 0
   totalRvC = 0
   totalRvV = 0
   totalRvO = 0
   totalRvS = 0
   totalRvVAT = 0
   totalInvoice = 0
   totalReceive = 0
   totalRemain = 0

   For i = 1 To RowCount
      newOrgParent = cls.GetValue(COL_215.C_ORG_PARENT_CODE)
      newOrgTask = cls.GetValue(COL_215.C_ORG_TASK_NAME)
      orgTaskCode = cls.GetValue(COL_215.C_ORG_TASK_CODE)
            
      If i = 1 Then
        oldOrgParent = newOrgParent
        oldOrgTask = newOrgTask
      End If
      
      'รวมตาม Pool
      If newOrgParent <> oldOrgParent Then
         pdata(COL_215.C_ORG_CODE) = ""
         pdata(COL_215.C_ORG_NAME) = "รวม"
         pdata(COL_215.C_INV_W_AMT) = Format_Money(str(invoiceW))
         pdata(COL_215.C_RV_W_AMT) = Format_Money(str(receiveW))
         pdata(COL_215.C_REMAIN_W_AMT) = Format_Money(str(remainW))
         pdata(COL_215.C_INV_C_AMT) = Format_Money(str(invoiceC))
         pdata(COL_215.C_RV_C_AMT) = Format_Money(str(receiveC))
         pdata(COL_215.C_REMAIN_C_AMT) = Format_Money(str(remainC))
         pdata(COL_215.C_INV_V_AMT) = Format_Money(str(invoiceV))
         pdata(COL_215.C_RV_V_AMT) = Format_Money(str(receiveV))
         pdata(COL_215.C_REMAIN_V_AMT) = Format_Money(str(remainV))
         pdata(COL_215.C_INV_O_AMT) = Format_Money(str(invoiceO))
         pdata(COL_215.C_RV_O_AMT) = Format_Money(str(receiveO))
         pdata(COL_215.C_REMAIN_O_AMT) = Format_Money(str(remainO))
         pdata(COL_215.C_INV_S_AMT) = Format_Money(str(invoiceS))
         pdata(COL_215.C_RV_S_AMT) = Format_Money(str(receiveS))
         pdata(COL_215.C_REMAIN_S_AMT) = Format_Money(str(remainS))
         pdata(COL_215.C_TOT_INV_AMT) = Format_Money(str(invoiceAmt))
         pdata(COL_215.C_TOT_RV_AMT) = Format_Money(str(receiveAmt))
         pdata(COL_215.C_TOT_REMAIN_AMT) = Format_Money(str(remainAmt))
         mArray.Add pdata
         
         invoiceW = 0
         invoiceC = 0
         invoiceV = 0
         invoiceO = 0
         invoiceS = 0
         invoiceVAT = 0
         receiveW = 0
         receiveC = 0
         receiveV = 0
         receiveO = 0
         receiveS = 0
         receiveVAT = 0
         remainW = 0
         remainC = 0
         remainV = 0
         remainO = 0
         remainS = 0
         remainVAT = 0
         invoiceAmt = 0
         receiveAmt = 0
         remainAmt = 0
      End If
      
      'รวมตาม Task
       If newOrgTask <> oldOrgTask Then
          If oldOrgTaskCode = "02" Then
                invTaskW = invCenterW + invTaskW
                invTaskC = invCenterC + invTaskC
                invTaskV = invCenterV + invTaskV
                invTaskO = invCenterO + invTaskO
                invTaskS = invCenterS + invTaskS
                
                recTaskW = recCenterW + recTaskW
                recTaskC = recCenterC + recTaskC
                recTaskV = recCenterV + recTaskV
                recTaskO = recCenterO + recTaskO
                recTaskS = recCenterS + recTaskS
                
                remainTaskW = remainCenterW + remainTaskW
                remainTaskC = remainCenterC + remainTaskC
                remainTaskV = remainCenterV + remainTaskV
                remainTaskO = remainCenterO + remainTaskO
                remainTaskS = remainCenterS + remainTaskS
                
                invTaskAmt = invCenterAmt + invTaskAmt
                recTaskAmt = recCenterAmt + recTaskAmt
                remainTaskAmt = remainCenterAmt + remainTaskAmt
          End If
         
         pdata(COL_215.C_ORG_CODE) = ""
         pdata(COL_215.C_ORG_NAME) = "รวม" & oldOrgTask
         pdata(COL_215.C_INV_W_AMT) = Format_Money(str(invTaskW))
         pdata(COL_215.C_RV_W_AMT) = Format_Money(str(recTaskW))
         pdata(COL_215.C_REMAIN_W_AMT) = Format_Money(str(remainTaskW))
         pdata(COL_215.C_INV_C_AMT) = Format_Money(str(invTaskC))
         pdata(COL_215.C_RV_C_AMT) = Format_Money(str(recTaskC))
         pdata(COL_215.C_REMAIN_C_AMT) = Format_Money(str(remainTaskC))
         pdata(COL_215.C_INV_V_AMT) = Format_Money(str(invTaskV))
         pdata(COL_215.C_RV_V_AMT) = Format_Money(str(recTaskV))
         pdata(COL_215.C_REMAIN_V_AMT) = Format_Money(str(remainTaskV))
         pdata(COL_215.C_INV_O_AMT) = Format_Money(str(invTaskO))
         pdata(COL_215.C_RV_O_AMT) = Format_Money(str(recTaskO))
         pdata(COL_215.C_REMAIN_O_AMT) = Format_Money(str(remainTaskO))
         pdata(COL_215.C_INV_S_AMT) = Format_Money(str(invTaskS))
         pdata(COL_215.C_RV_S_AMT) = Format_Money(str(recTaskS))
         pdata(COL_215.C_REMAIN_S_AMT) = Format_Money(str(remainTaskS))
         pdata(COL_215.C_TOT_INV_AMT) = Format_Money(str(invTaskAmt))
         pdata(COL_215.C_TOT_RV_AMT) = Format_Money(str(recTaskAmt))
         pdata(COL_215.C_TOT_REMAIN_AMT) = Format_Money(str(remainTaskAmt))
         
         If oldOrgTaskCode = "01" Then
            invCenterW = invTaskW
            invCenterC = invTaskC
            invCenterV = invTaskV
            invCenterO = invTaskO
            invCenterS = invTaskS
            
            recCenterW = recTaskW
            recCenterC = recTaskC
            recCenterV = recTaskV
            recCenterO = recTaskO
            recCenterS = recTaskS
            
            remainCenterW = remainTaskW
            remainCenterC = remainTaskC
            remainCenterV = remainTaskV
            remainCenterO = remainTaskO
            remainCenterS = remainTaskS
            
            invCenterAmt = invTaskAmt
            recCenterAmt = recTaskAmt
            remainCenterAmt = remainTaskAmt
         End If
         
         invTaskW = 0
         invTaskC = 0
         invTaskV = 0
         invTaskO = 0
         invTaskS = 0
         invTaskVAT = 0
         recTaskW = 0
         recTaskC = 0
         recTaskV = 0
         recTaskO = 0
         recTaskS = 0
         recTaskVAT = 0
         remainTaskW = 0
         remainTaskC = 0
         remainTaskV = 0
         remainTaskO = 0
         remainTaskS = 0
         remainTaskVAT = 0
         invTaskAmt = 0
         recTaskAmt = 0
         remainTaskAmt = 0
         mArray.Add pdata
      End If
      
         pdata(COL_215.C_ORG_CODE) = cls.GetValue(COL_215.C_ORG_CODE)
         pdata(COL_215.C_ORG_NAME) = cls.GetValue(COL_215.C_ORG_NAME)
         pdata(COL_215.C_INV_W_AMT) = Format_Money(cls.GetValue(COL_215.C_INV_W_AMT))
         pdata(COL_215.C_RV_W_AMT) = Format_Money(cls.GetValue(COL_215.C_RV_W_AMT))
         pdata(COL_215.C_REMAIN_W_AMT) = Format_Money(cls.GetValue(COL_215.C_REMAIN_W_AMT))
         pdata(COL_215.C_INV_C_AMT) = Format_Money(cls.GetValue(COL_215.C_INV_C_AMT))
         pdata(COL_215.C_RV_C_AMT) = Format_Money(cls.GetValue(COL_215.C_RV_C_AMT))
         pdata(COL_215.C_REMAIN_C_AMT) = Format_Money(cls.GetValue(COL_215.C_REMAIN_C_AMT))
         pdata(COL_215.C_INV_V_AMT) = Format_Money(cls.GetValue(COL_215.C_INV_V_AMT))
         pdata(COL_215.C_RV_V_AMT) = Format_Money(cls.GetValue(COL_215.C_RV_V_AMT))
         pdata(COL_215.C_REMAIN_V_AMT) = Format_Money(cls.GetValue(COL_215.C_REMAIN_V_AMT))
         pdata(COL_215.C_INV_O_AMT) = Format_Money(cls.GetValue(COL_215.C_INV_O_AMT))
         pdata(COL_215.C_RV_O_AMT) = Format_Money(cls.GetValue(COL_215.C_RV_O_AMT))
         pdata(COL_215.C_REMAIN_O_AMT) = Format_Money(cls.GetValue(COL_215.C_REMAIN_O_AMT))
         pdata(COL_215.C_INV_S_AMT) = Format_Money(cls.GetValue(COL_215.C_INV_S_AMT))
         pdata(COL_215.C_RV_S_AMT) = Format_Money(cls.GetValue(COL_215.C_RV_S_AMT))
         pdata(COL_215.C_REMAIN_S_AMT) = Format_Money(cls.GetValue(COL_215.C_REMAIN_S_AMT))
         pdata(COL_215.C_TOT_INV_AMT) = Format_Money(cls.GetValue(COL_215.C_TOT_INV_AMT))
         pdata(COL_215.C_TOT_RV_AMT) = Format_Money(cls.GetValue(COL_215.C_TOT_RV_AMT))
         pdata(COL_215.C_TOT_REMAIN_AMT) = Format_Money(cls.GetValue(COL_215.C_TOT_REMAIN_AMT))
            
         ' เก็บค่าผลรวมตาม Poll
         invoiceW = invoiceW + CDbl(Unformat_Money(pdata(COL_215.C_INV_W_AMT)))
         invoiceC = invoiceC + CDbl(Unformat_Money(pdata(COL_215.C_INV_C_AMT)))
         invoiceV = invoiceV + CDbl(Unformat_Money(pdata(COL_215.C_INV_V_AMT)))
         invoiceO = invoiceO + CDbl(Unformat_Money(pdata(COL_215.C_INV_O_AMT)))
         invoiceS = invoiceS + CDbl(Unformat_Money(pdata(COL_215.C_INV_S_AMT)))
'         invoiceVAT = invoiceVAT + CDbl(Unformat_Money(pData(COL_215.C_INV_VAT_AMT)))
         receiveW = receiveW + CDbl(Unformat_Money(pdata(COL_215.C_RV_W_AMT)))
         receiveC = receiveC + CDbl(Unformat_Money(pdata(COL_215.C_RV_C_AMT)))
         receiveV = receiveV + CDbl(Unformat_Money(pdata(COL_215.C_RV_V_AMT)))
         receiveO = receiveO + CDbl(Unformat_Money(pdata(COL_215.C_RV_O_AMT)))
         receiveS = receiveS + CDbl(Unformat_Money(pdata(COL_215.C_RV_S_AMT)))
'         receiveVAT = receiveVAT + CDbl(Unformat_Money(pData(COL_215.C_RV_VAT_AMT)))
         remainW = remainW + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_W_AMT)))
         remainC = remainC + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_C_AMT)))
         remainV = remainV + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_V_AMT)))
         remainO = remainO + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_O_AMT)))
         remainS = remainS + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_S_AMT)))
'         remainVAT = remainVAT + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_VAT_AMT)))
         invoiceAmt = invoiceAmt + CDbl(Unformat_Money(pdata(COL_215.C_TOT_INV_AMT)))
         receiveAmt = receiveAmt + CDbl(Unformat_Money(pdata(COL_215.C_TOT_RV_AMT)))
         remainAmt = remainAmt + CDbl(Unformat_Money(pdata(COL_215.C_TOT_REMAIN_AMT)))
                                 
         ' เก็บค่าผลรวมตาม Task
         invTaskW = invTaskW + CDbl(Unformat_Money(pdata(COL_215.C_INV_W_AMT)))
         invTaskC = invTaskC + CDbl(Unformat_Money(pdata(COL_215.C_INV_C_AMT)))
         invTaskV = invTaskV + CDbl(Unformat_Money(pdata(COL_215.C_INV_V_AMT)))
         invTaskO = invTaskO + CDbl(Unformat_Money(pdata(COL_215.C_INV_O_AMT)))
         invTaskS = invTaskS + CDbl(Unformat_Money(pdata(COL_215.C_INV_S_AMT)))
'         invoiceVAT = invoiceVAT + CDbl(Unformat_Money(pData(COL_215.C_INV_VAT_AMT)))
         recTaskW = recTaskW + CDbl(Unformat_Money(pdata(COL_215.C_RV_W_AMT)))
         recTaskC = recTaskC + CDbl(Unformat_Money(pdata(COL_215.C_RV_C_AMT)))
         recTaskV = recTaskV + CDbl(Unformat_Money(pdata(COL_215.C_RV_V_AMT)))
         recTaskO = recTaskO + CDbl(Unformat_Money(pdata(COL_215.C_RV_O_AMT)))
         recTaskS = recTaskS + CDbl(Unformat_Money(pdata(COL_215.C_RV_S_AMT)))
'         receiveVAT = receiveVAT + CDbl(Unformat_Money(pData(COL_215.C_RV_VAT_AMT)))
         remainTaskW = remainTaskW + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_W_AMT)))
         remainTaskC = remainTaskC + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_C_AMT)))
         remainTaskV = remainTaskV + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_V_AMT)))
         remainTaskO = remainTaskO + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_O_AMT)))
         remainTaskS = remainTaskS + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_S_AMT)))
'         remainVAT = remainVAT + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_VAT_AMT)))
         invTaskAmt = invTaskAmt + CDbl(Unformat_Money(pdata(COL_215.C_TOT_INV_AMT)))
         recTaskAmt = recTaskAmt + CDbl(Unformat_Money(pdata(COL_215.C_TOT_RV_AMT)))
         remainTaskAmt = remainTaskAmt + CDbl(Unformat_Money(pdata(COL_215.C_TOT_REMAIN_AMT)))
         
'          เก็บค่าผลรวมตามงานก่อสร้าง
         If (orgTaskCode = "03") Or (orgTaskCode = "04") Then
                invBuildW = invBuildW + CDbl(Unformat_Money(pdata(COL_215.C_INV_W_AMT)))
                invBuildC = invBuildC + CDbl(Unformat_Money(pdata(COL_215.C_INV_C_AMT)))
                invBuildV = invBuildV + CDbl(Unformat_Money(pdata(COL_215.C_INV_V_AMT)))
                invBuildO = invBuildO + CDbl(Unformat_Money(pdata(COL_215.C_INV_O_AMT)))
                invBuildS = invBuildS + CDbl(Unformat_Money(pdata(COL_215.C_INV_S_AMT)))
                'invoiceVAT = invoiceVAT + CDbl(Unformat_Money(pData(COL_215.C_INV_VAT_AMT)))
                recBuildW = recBuildW + CDbl(Unformat_Money(pdata(COL_215.C_RV_W_AMT)))
                recBuildC = recBuildC + CDbl(Unformat_Money(pdata(COL_215.C_RV_C_AMT)))
                recBuildV = recBuildV + CDbl(Unformat_Money(pdata(COL_215.C_RV_V_AMT)))
                recBuildO = recBuildO + CDbl(Unformat_Money(pdata(COL_215.C_RV_O_AMT)))
                recBuildS = recBuildS + CDbl(Unformat_Money(pdata(COL_215.C_RV_S_AMT)))
                'receiveVAT = receiveVAT + CDbl(Unformat_Money(pData(COL_215.C_RV_VAT_AMT)))
                remainBuildW = remainBuildW + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_W_AMT)))
                remainBuildC = remainBuildC + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_C_AMT)))
                remainBuildV = remainBuildV + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_V_AMT)))
                remainBuildO = remainBuildO + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_O_AMT)))
                remainBuildS = remainBuildS + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_S_AMT)))
                'remainVAT = remainVAT + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_VAT_AMT)))
                invBuildAmt = invBuildAmt + CDbl(Unformat_Money(pdata(COL_215.C_TOT_INV_AMT)))
                recBuildAmt = recBuildAmt + CDbl(Unformat_Money(pdata(COL_215.C_TOT_RV_AMT)))
                remainBuildAmt = remainBuildAmt + CDbl(Unformat_Money(pdata(COL_215.C_TOT_REMAIN_AMT)))
                
                hasBuildTask = "Y"
         End If
         
           'รวมทั้งสิ้น
         totalInvW = totalInvW + CDbl(Unformat_Money(pdata(COL_215.C_INV_W_AMT)))
         totalInvC = totalInvC + CDbl(Unformat_Money(pdata(COL_215.C_INV_C_AMT)))
         totalInvV = totalInvV + CDbl(Unformat_Money(pdata(COL_215.C_INV_V_AMT)))
         totalInvO = totalInvO + CDbl(Unformat_Money(pdata(COL_215.C_INV_O_AMT)))
         totalInvS = totalInvS + CDbl(Unformat_Money(pdata(COL_215.C_INV_S_AMT)))
'         totalInvVAT = totalInvVAT + invoiceVAT
         totalRvW = totalRvW + CDbl(Unformat_Money(pdata(COL_215.C_RV_W_AMT)))
         totalRvC = totalRvC + CDbl(Unformat_Money(pdata(COL_215.C_RV_C_AMT)))
         totalRvV = totalRvV + CDbl(Unformat_Money(pdata(COL_215.C_RV_V_AMT)))
         totalRvO = totalRvO + CDbl(Unformat_Money(pdata(COL_215.C_RV_O_AMT)))
         totalRvS = totalRvS + CDbl(Unformat_Money(pdata(COL_215.C_RV_S_AMT)))
'         totalRvVAT = totalRvVAT + receiveVAT
         totalRemainW = totalRemainW + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_W_AMT)))
         totalRemainC = totalRemainC + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_C_AMT)))
         totalRemainV = totalRemainV + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_V_AMT)))
         totalRemainO = totalRemainO + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_O_AMT)))
         totalRemainS = totalRemainS + CDbl(Unformat_Money(pdata(COL_215.C_REMAIN_S_AMT)))
'         totalRemainVAT = totalRemainVAT + remainVAT
         totalInvoice = totalInvoice + CDbl(Unformat_Money(pdata(COL_215.C_TOT_INV_AMT)))
         totalReceive = totalReceive + CDbl(Unformat_Money(pdata(COL_215.C_TOT_RV_AMT)))
         totalRemain = totalRemain + CDbl(Unformat_Money(pdata(COL_215.C_TOT_REMAIN_AMT)))
         oldOrgParent = newOrgParent
         oldOrgTask = newOrgTask
         oldOrgTaskCode = orgTaskCode
         mArray.Add pdata
   Next i
   
   ' ผลรวมของรายการสุดท้าย รวมตาม Pool
   pdata(COL_215.C_ORG_CODE) = ""
   pdata(COL_215.C_ORG_NAME) = "รวม"
   pdata(COL_215.C_INV_W_AMT) = Format_Money(str(invoiceW))
   pdata(COL_215.C_RV_W_AMT) = Format_Money(str(receiveW))
   pdata(COL_215.C_REMAIN_W_AMT) = Format_Money(str(remainW))
   pdata(COL_215.C_INV_C_AMT) = Format_Money(str(invoiceC))
   pdata(COL_215.C_RV_C_AMT) = Format_Money(str(receiveC))
   pdata(COL_215.C_REMAIN_C_AMT) = Format_Money(str(remainC))
   pdata(COL_215.C_INV_V_AMT) = Format_Money(str(invoiceV))
   pdata(COL_215.C_RV_V_AMT) = Format_Money(str(receiveV))
   pdata(COL_215.C_REMAIN_V_AMT) = Format_Money(str(remainV))
   pdata(COL_215.C_INV_O_AMT) = Format_Money(str(invoiceO))
   pdata(COL_215.C_RV_O_AMT) = Format_Money(str(receiveO))
   pdata(COL_215.C_REMAIN_O_AMT) = Format_Money(str(remainO))
   pdata(COL_215.C_INV_S_AMT) = Format_Money(str(invoiceS))
   pdata(COL_215.C_RV_S_AMT) = Format_Money(str(receiveS))
   pdata(COL_215.C_REMAIN_S_AMT) = Format_Money(str(remainS))
   pdata(COL_215.C_TOT_INV_AMT) = Format_Money(str(invoiceAmt))
   pdata(COL_215.C_TOT_RV_AMT) = Format_Money(str(receiveAmt))
   pdata(COL_215.C_TOT_REMAIN_AMT) = Format_Money(str(remainAmt))
   mArray.Add pdata
   
   'รวมตาม Task
    pdata(COL_215.C_ORG_CODE) = ""
    pdata(COL_215.C_ORG_NAME) = "รวม" & newOrgTask
    pdata(COL_215.C_INV_W_AMT) = Format_Money(str(invTaskW))
    pdata(COL_215.C_RV_W_AMT) = Format_Money(str(recTaskW))
    pdata(COL_215.C_REMAIN_W_AMT) = Format_Money(str(remainTaskW))
    pdata(COL_215.C_INV_C_AMT) = Format_Money(str(invTaskC))
    pdata(COL_215.C_RV_C_AMT) = Format_Money(str(recTaskC))
    pdata(COL_215.C_REMAIN_C_AMT) = Format_Money(str(remainTaskC))
    pdata(COL_215.C_INV_V_AMT) = Format_Money(str(invTaskV))
    pdata(COL_215.C_RV_V_AMT) = Format_Money(str(recTaskV))
    pdata(COL_215.C_REMAIN_V_AMT) = Format_Money(str(remainTaskV))
    pdata(COL_215.C_INV_O_AMT) = Format_Money(str(invTaskO))
    pdata(COL_215.C_RV_O_AMT) = Format_Money(str(recTaskO))
    pdata(COL_215.C_REMAIN_O_AMT) = Format_Money(str(remainTaskO))
    pdata(COL_215.C_INV_S_AMT) = Format_Money(str(invTaskS))
    pdata(COL_215.C_RV_S_AMT) = Format_Money(str(recTaskS))
    pdata(COL_215.C_REMAIN_S_AMT) = Format_Money(str(remainTaskS))
    pdata(COL_215.C_TOT_INV_AMT) = Format_Money(str(invTaskAmt))
    pdata(COL_215.C_TOT_RV_AMT) = Format_Money(str(recTaskAmt))
    pdata(COL_215.C_TOT_REMAIN_AMT) = Format_Money(str(remainTaskAmt))
    mArray.Add pdata
         
    'ผลรวมตามงานก่อสร้าง
    If hasBuildTask = "Y" Then
        pdata(COL_215.C_ORG_CODE) = ""
        pdata(COL_215.C_ORG_NAME) = "รวมงานก่อสร้าง"
        pdata(COL_215.C_INV_W_AMT) = Format_Money(str(invBuildW))
        pdata(COL_215.C_RV_W_AMT) = Format_Money(str(recBuildW))
        pdata(COL_215.C_REMAIN_W_AMT) = Format_Money(str(remainBuildW))
        pdata(COL_215.C_INV_C_AMT) = Format_Money(str(invBuildC))
        pdata(COL_215.C_RV_C_AMT) = Format_Money(str(recBuildC))
        pdata(COL_215.C_REMAIN_C_AMT) = Format_Money(str(remainBuildC))
        pdata(COL_215.C_INV_V_AMT) = Format_Money(str(invBuildV))
        pdata(COL_215.C_RV_V_AMT) = Format_Money(str(recBuildV))
        pdata(COL_215.C_REMAIN_V_AMT) = Format_Money(str(remainBuildV))
        pdata(COL_215.C_INV_O_AMT) = Format_Money(str(invBuildO))
        pdata(COL_215.C_RV_O_AMT) = Format_Money(str(recBuildO))
        pdata(COL_215.C_REMAIN_O_AMT) = Format_Money(str(remainBuildO))
        pdata(COL_215.C_INV_S_AMT) = Format_Money(str(invBuildS))
        pdata(COL_215.C_RV_S_AMT) = Format_Money(str(recBuildS))
        pdata(COL_215.C_REMAIN_S_AMT) = Format_Money(str(remainBuildS))
        pdata(COL_215.C_TOT_INV_AMT) = Format_Money(str(invBuildAmt))
        pdata(COL_215.C_TOT_RV_AMT) = Format_Money(str(recBuildAmt))
        pdata(COL_215.C_TOT_REMAIN_AMT) = Format_Money(str(remainBuildAmt))
        mArray.Add pdata
    End If
    
   ' ผลรวมทั้งสิ้น
   pdata(COL_215.C_ORG_CODE) = ""
   pdata(COL_215.C_ORG_NAME) = "รวมทั้งสิ้น"
   pdata(COL_215.C_INV_W_AMT) = Format_Money(str(totalInvW))
   pdata(COL_215.C_RV_W_AMT) = Format_Money(str(totalRvW))
   pdata(COL_215.C_REMAIN_W_AMT) = Format_Money(str(totalRemainW))
   pdata(COL_215.C_INV_C_AMT) = Format_Money(str(totalInvC))
   pdata(COL_215.C_RV_C_AMT) = Format_Money(str(totalRvC))
   pdata(COL_215.C_REMAIN_C_AMT) = Format_Money(str(totalRemainC))
   pdata(COL_215.C_INV_V_AMT) = Format_Money(str(totalInvV))
   pdata(COL_215.C_RV_V_AMT) = Format_Money(str(totalRvV))
   pdata(COL_215.C_REMAIN_V_AMT) = Format_Money(str(totalRemainV))
   pdata(COL_215.C_INV_O_AMT) = Format_Money(str(totalInvO))
   pdata(COL_215.C_RV_O_AMT) = Format_Money(str(totalRvO))
   pdata(COL_215.C_REMAIN_O_AMT) = Format_Money(str(totalRemainO))
   pdata(COL_215.C_INV_S_AMT) = Format_Money(str(totalInvS))
   pdata(COL_215.C_RV_S_AMT) = Format_Money(str(totalRvS))
   pdata(COL_215.C_REMAIN_S_AMT) = Format_Money(str(totalRemainS))
   pdata(COL_215.C_TOT_INV_AMT) = Format_Money(str(totalInvoice))
   pdata(COL_215.C_TOT_RV_AMT) = Format_Money(str(totalReceive))
   pdata(COL_215.C_TOT_REMAIN_AMT) = Format_Money(str(totalRemain))
   mArray.Add pdata

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long, j As Long

Dim strAdjust As String
Dim strFormat As String
Dim strprint As String

Dim dTotalAmtByOrg As Double

   Operate = False
   
   With mvsp
      HEAD_FORMAT = "<0|^100|>0;"
      DETAIL_FORMAT = "^3|<7|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5;"
      COLUMN_FORMAT = "^3|^7|^5|^5|^5|^5|^5|^5|^5|^5|^5|^5|^5|^5|^5|^5|^5|^5|^5|^5;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      
      If mBlnExportFileOnly Then
         .ForcePrintData = False
         .ForceExportData = True
      End If
   
      Call GetData(errcode)
      
      .StartDoc (True)
   
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll

         For i = 1 To mArray.ItemCount
            strprint = mArray(i, COL_215.C_ORG_CODE) & "|" & mArray(i, COL_215.C_ORG_NAME) & "|" & _
                             mArray(i, COL_215.C_INV_W_AMT) & "|" & mArray(i, COL_215.C_RV_W_AMT) & "|" & mArray(i, COL_215.C_REMAIN_W_AMT) & "|" & _
                             mArray(i, COL_215.C_INV_C_AMT) & "|" & mArray(i, COL_215.C_RV_C_AMT) & "|" & mArray(i, COL_215.C_REMAIN_C_AMT) & "|" & _
                             mArray(i, COL_215.C_INV_V_AMT) & "|" & mArray(i, COL_215.C_RV_V_AMT) & "|" & mArray(i, COL_215.C_REMAIN_V_AMT) & "|" & _
                             mArray(i, COL_215.C_INV_O_AMT) & "|" & mArray(i, COL_215.C_RV_O_AMT) & "|" & mArray(i, COL_215.C_REMAIN_O_AMT) & "|" & _
                             mArray(i, COL_215.C_INV_S_AMT) & "|" & mArray(i, COL_215.C_RV_S_AMT) & "|" & mArray(i, COL_215.C_REMAIN_S_AMT) & "|" & _
                             mArray(i, COL_215.C_TOT_INV_AMT) & "|" & mArray(i, COL_215.C_TOT_RV_AMT) & "|" & mArray(i, COL_215.C_TOT_REMAIN_AMT)
            
            Call .AddTable_MAdj(DETAIL_FORMAT, strprint, mCol(), "0|0.9|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0")
        
         Next i
         
'         For i = 1 To mArray.ItemCount
'
'            strAdjust = "|0.90"
'            strprint = "" & mArray(i, COL_215.C_ORG_CODE) & "|" & mArray(i, COL_215.C_ORG_NAME)
'            strFormat = "^2|<5"
'
'            dTotalAmtByOrg = 0
'
'            For j = 1 To mCArray_M.ItemCount
'
'               strFormat = strFormat & "|>4"
'               strprint = strprint & "|" & Format_Money(mArray(i + (j - 1), COL_215.C_EXP_AMT))
'               strAdjust = strAdjust & "|"
'
'               dTotalAmtByOrg = dTotalAmtByOrg + val(mArray(i + (j - 1), COL_215.C_EXP_AMT))
'
'            Next j
'
'            i = i + mCArray_M.ItemCount - 1
'
'            strAdjust = strAdjust & "|"
'            strFormat = strFormat & "|>4;"
'            strprint = strprint & "|" & Format_Money(CStr(dTotalAmtByOrg))
'
'            If dTotalAmtByOrg > 0 Then
'               Call .AddTable_MAdj(strFormat, strprint, mCol(), strAdjust)
'            End If
'
'         Next i

      .EndDoc
      
      End With

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function


