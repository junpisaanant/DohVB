VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR131"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements clsReport

Private Const SCREEN_ID = "ACCR131"
Private Const TITLE_NAME As String = "รายงานผลการใช้จ่ายเงินแยกตามค่าใช้จ่าย ประจำปีงบประมาณ"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1


Private mArray As CgrdArray
Private mCArray_M As CgrdArray
Private mCArray_AH As CgrdArray
Private mCArray_AD As CgrdArray
Private mCArray_D As CgrdArray


Private mExcel As Object
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private MODULE_NAME As String
Private isLastPage As Boolean
Dim strprint As String
Dim mCol() As Long

Private mRemainAmt As String

Private mBlnExportFileOnly As Boolean

Private Enum M_COL
   C_CODE = 0
   C_START_DATE
   C_END_DATE
   C_NAME
   C_CNT
End Enum

Private Enum AH_COL
   C_ACC_ID
   C_ACC_CODE
   C_ACC_NAME
   C_CNT
End Enum

Private Enum AD_COL
   C_ACC_ID
   C_ACC_CODE
   C_USE_AMT
   C_CNT
End Enum

Private Enum D_COL
   C_ORG_FULLCODE
   C_ORG_NAME
   C_MIN_SEND_NO
   C_MAX_SEND_NO
   C_YEAR_MONTH
   C_BRANCH_BUDGET_AMT
   C_RETURN_AMT
   C_TRANSFER_AMT
   C_DATA_GROUP
   C_CNT
End Enum

Private Sub Class_Initialize()
On Error GoTo ErrHandle

    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    mBlnExportFileOnly = True
    
    Set mCArray_M = New CgrdArray
    Set mCArray_AH = New CgrdArray
    Set mCArray_AD = New CgrdArray
    Set mCArray_D = New CgrdArray
    
    
    
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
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

   mvsp.CancelPrintFile = mvsp.SaveFile And Not isLastPage
   Call PrintFooterGlobal(mvsp, SCREEN_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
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
      
       sHeader1 = TITLE_NAME & " " & mParam("BUDGET_YEAR")
       sHeader2 = "ตั้งแต่วันที่ 1 ตุลาคม " & (val(mParam("BUDGET_YEAR")) - 1) & " ถึงวันที่ " & ThaiLongDate(mParam("MAX_DATE"))
       sHeader3 = "รหัสค่าใช้จ่าย " & mParam("EXP_CODE") & " : " & mParam("EXP_NAME")
       Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<23|^52|>25;", fmtHeader2:="<23|^52|>25;", fmtHeader3:="<23|^52|>25;")

'       HEAD_FORMAT = "<23|^52|>25;"
'
'       strFormat = "|" & TITLE_NAME & " " & mParam("BUDGET_YEAR") & "|"
'       Call .AddTable(HEAD_FORMAT, "", strFormat, pcol())
       
'      .StartTable
'            strprint = "|ตั้งแต่วันที่ 1 ตุลาคม " & (val(mParam("BUDGET_YEAR")) - 1) & " ถึงวันที่ " & ThaiLongDate(mParam("MAX_DATE"))
'            strprint = strprint & "|วันที่พิมพ์: " & GetServerUserDate(True)
'
'            Call .AddTable(HEAD_FORMAT, "", strprint, pcol())
'            Call .TableCell(False, tcFontBold, 1, 3)
'            Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
'      .EndTable
      
'        strFormat = "|รหัสค่าใช้จ่าย " & mParam("EXP_CODE") & " : " & mParam("EXP_NAME") & "|"
'        Call mvsp.AddTable_MAdj(HEAD_FORMAT, strFormat, pcol, "")

        .FontSize = G_FONTSIZETOP - 4
        .FontBold = False
        .FreeLine
        HEAD_FORMAT = "<10|<90|>0;"
        strFormat = "เงื่อนไข: |"
        If mParam("ORG_CODE_FR") <> gConstOrgFormat And mParam("ORG_CODE_FR") <> "" Then
            If mParam("ORG_CODE_TO") <> gConstOrgFormat And mParam("ORG_CODE_TO") <> mParam("ORG_CODE_FR") Then
                strFormat = strFormat & "หน่วยงาน " & Format_Org(mParam("ORG_CODE_FR")) & " ถึง " & Format_Org(mParam("ORG_CODE_TO"))
            Else
                strFormat = strFormat & "หน่วยงาน " & Format_Org(mParam("ORG_CODE_FR")) & " " & mParam("ORG_NAME_FR")
            End If
        End If
        strFormat = strFormat & "|"
        Call mvsp.AddTable_MAdj(HEAD_FORMAT, strFormat, pcol, "")
                      
        .FreeLine
      
      Call PrintHeader

      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

      .CancelPrintFile = False
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle

   Dim pcol() As Long
   Dim tbdTemp As TableBorderSettings
   
   Dim strAdj As String
   Dim strFormat As String
   Dim strprint As String
   Dim strPrint2 As String
   Dim strPrint3 As String
   Dim sColName As String
   Dim sEndDate As String
   
   Dim i As Long
   Dim k As Long

   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = True
      .TableBorder = tbAll
      
      tbdTemp = .TableBorder
      
      .StartTable
      strAdj = "|||"
      strFormat = "^2|^5|^2|^4"
      strprint = "รหัส|หน่วยงาน|โอนขายบิล|"
      strPrint2 = "หน่วยงาน||งวดที่|จำนวนเงิน"
      strPrint3 = "|||"

      For i = 1 To mCArray_M.ItemCount
         sColName = mCArray_M(i, M_COL.C_NAME)
         sEndDate = mCArray_M(i, M_COL.C_END_DATE)
   
         strFormat = strFormat & "|^4|^4"
         strprint = strprint & "|" & sColName & "|"
         strPrint2 = strPrint2 & "|โอนกลับ|ถัวจ่าย"
         strPrint3 = strPrint3 & "||"
         
         For k = 1 To mCArray_AH.ItemCount
            sColName = mCArray_AH(k, AH_COL.C_ACC_CODE) & " " & mCArray_AH(k, AH_COL.C_ACC_NAME)
            strFormat = strFormat & "|^4"
            strprint = strprint & "|"
            strPrint2 = strPrint2 & "|" & IIf(k = 1, "เบิกจ่ายจริง แยกตามรหัสบัญชี", "")
            strPrint3 = strPrint3 & "|" & sColName
         Next k
         
         strFormat = strFormat & "|^4"
         strprint = strprint & "|"
         strPrint2 = strPrint2 & "|คงเหลือ"
         strPrint3 = strPrint3 & "|"
      Next i

      strFormat = strFormat & "|^4|^4"
      strprint = strprint & "|รวมโอนกลับ|รวมถัวจ่าย"
      strPrint2 = strPrint2 & "|สะสม " & sEndDate & "|สะสม " & sEndDate
      strPrint3 = strPrint3 & "||"
      
      For k = 1 To mCArray_AH.ItemCount
         sColName = mCArray_AH(k, AH_COL.C_ACC_CODE) & " " & mCArray_AH(k, AH_COL.C_ACC_NAME)
         strFormat = strFormat & "|^4"
         strprint = strprint & "|" & IIf(k = 1, "รวมเบิกจ่ายจริง", "")
         strPrint2 = strPrint2 & "|" & IIf(k = 1, "สะสม " & sEndDate, "")
         strPrint3 = strPrint3 & "|" & sColName
      Next k
      
      strFormat = strFormat & "|^4;"
      strprint = strprint & "|คงเหลือ"
      strPrint2 = strPrint2 & "|สะสม " & sEndDate
      strPrint3 = strPrint3 & "|"
      
      Call .AddTable(strFormat, "", strprint, mCol())
      Call .AddTable(strFormat, "", strPrint2, mCol())
      Call .AddTable(strFormat, "", strPrint3, mCol())
'      Call .AddTable_MAdj(strFormat, strPrint, mCol(), strAdj)
'      Call .AddTable_MAdj(strFormat, strPrint2, mCol(), strAdj)
'      Call .AddTable_MAdj(strFormat, strPrint3, mCol(), strAdj)

      .EndTable

   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   
   Dim cls As clsPipeData
   Dim clsSub As clsPipeData
   Dim i As Long
   Dim k As Long
   Dim iRowCount_M As Long
   Dim iRowCount_AH As Long
   Dim iRowCount_AD As Long
   Dim iRowCount_D As Long
   
   Dim sStartDate As String
   Dim sEndDate As String
   
   GetData = False
  
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "MAX_DATE", mParam("MAX_DATE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "EXP_ID", mParam("EXP_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_FR", mParam("ORG_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_TO", mParam("ORG_CODE_TO")) Then GoTo BEFORE_EXIT
      
   If Not CallService(gSaSc, "A1_RepACCR131", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, errcode) Then GoTo BEFORE_EXIT
   
   
   'Get Header YEAR_MONTH Column
   Call mCArray_M.Init(M_COL.C_CNT)
   iRowCount_M = val(SASDGetValue(gSaSc, lngSout, "M_ROW_CNT"))
   Set cls = New clsPipeData
   ReDim pdata(M_COL.C_CNT) As String
   With cls
      Call .Init(gSaSc, ColumnPipe, iRowCount_M, M_COL.C_CNT, lngSout)
      Call .SetValue(M_COL.C_CODE, "COL_CODE")
      Call .SetValue(M_COL.C_START_DATE, "START_DATE")
      Call .SetValue(M_COL.C_END_DATE, "END_DATE")
      
      For i = 0 To iRowCount_M - 1
         pdata(M_COL.C_CODE) = .GetValue(M_COL.C_CODE)
         sStartDate = .GetValue(M_COL.C_START_DATE)
         sEndDate = .GetValue(M_COL.C_END_DATE)
         pdata(M_COL.C_START_DATE) = sStartDate
         pdata(M_COL.C_END_DATE) = sEndDate
         pdata(M_COL.C_NAME) = sStartDate & " - " & sEndDate
         
         mCArray_M.Add pdata
      Next i
   End With
   
   
   'Get Header ACC Column
   Call mCArray_AH.Init(AH_COL.C_CNT)
   iRowCount_AH = val(SASDGetValue(gSaSc, lngSout, "AH_ROW_CNT"))
   Set cls = New clsPipeData
   ReDim pdata(AH_COL.C_CNT) As String
   With cls
      Call .Init(gSaSc, ColumnPipe, iRowCount_AH, AH_COL.C_CNT, lngSout)
      Call .SetValue(AH_COL.C_ACC_ID, "ACC_ID")
      Call .SetValue(AH_COL.C_ACC_CODE, "ACC_CODE")
      Call .SetValue(AH_COL.C_ACC_NAME, "ACC_NAME")
      
      For i = 0 To iRowCount_AH - 1
         pdata(AH_COL.C_ACC_ID) = .GetValue(AH_COL.C_ACC_ID)
         pdata(AH_COL.C_ACC_CODE) = .GetValue(AH_COL.C_ACC_CODE)
         pdata(AH_COL.C_ACC_NAME) = .GetValue(AH_COL.C_ACC_NAME)
         
         mCArray_AH.Add pdata
      Next i
   End With
   
   
   'Get Detail Data
   Call mCArray_D.Init(D_COL.C_CNT + (iRowCount_AH * AD_COL.C_CNT))
   iRowCount_D = val(SASDGetValue(gSaSc, lngSout, "D_ROW_CNT"))
   Set cls = New clsPipeData
   ReDim pdata(D_COL.C_CNT + (iRowCount_AH * AD_COL.C_CNT)) As String
   With cls
      Call .Init(gSaSc, ColumnPipe, iRowCount_D, D_COL.C_CNT, lngSout)
      Call .SetValue(D_COL.C_ORG_FULLCODE, "ORG_FULLCODE")
      Call .SetValue(D_COL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(D_COL.C_MIN_SEND_NO, "MIN_SEND_NO")
      Call .SetValue(D_COL.C_MAX_SEND_NO, "MAX_SEND_NO")
      Call .SetValue(D_COL.C_YEAR_MONTH, "YEAR_MONTH")
      Call .SetValue(D_COL.C_BRANCH_BUDGET_AMT, "BRANCH_BUDGET_AMT")
      Call .SetValue(D_COL.C_RETURN_AMT, "RETURN_AMT")
      Call .SetValue(D_COL.C_TRANSFER_AMT, "TRANSFER_AMT")
      Call .SetValue(D_COL.C_DATA_GROUP, "DATA_GROUP")
      
      For i = 0 To iRowCount_D - 1
         pdata(D_COL.C_ORG_FULLCODE) = .GetValue(D_COL.C_ORG_FULLCODE)
         pdata(D_COL.C_ORG_NAME) = .GetValue(D_COL.C_ORG_NAME)
         pdata(D_COL.C_MIN_SEND_NO) = .GetValue(D_COL.C_MIN_SEND_NO)
         pdata(D_COL.C_MAX_SEND_NO) = .GetValue(D_COL.C_MAX_SEND_NO)
         pdata(D_COL.C_YEAR_MONTH) = .GetValue(D_COL.C_YEAR_MONTH)
         pdata(D_COL.C_BRANCH_BUDGET_AMT) = .GetValue(D_COL.C_BRANCH_BUDGET_AMT)
         pdata(D_COL.C_RETURN_AMT) = .GetValue(D_COL.C_RETURN_AMT)
         pdata(D_COL.C_TRANSFER_AMT) = .GetValue(D_COL.C_TRANSFER_AMT)
         pdata(D_COL.C_DATA_GROUP) = .GetValue(D_COL.C_DATA_GROUP)
         
         iRowCount_AD = val(SASDGetValue_Array(gSaSc, lngSout, "AD_ROW_CNT", i))
         Set clsSub = New clsPipeData
         Call clsSub.Init(gSaSc, RowPipe, iRowCount_AD, AD_COL.C_CNT, lngSout)
         For k = 0 To iRowCount_AD - 1
            Call clsSub.SetValue(k, "ACC_DTL[" & i & "]")
            
            pdata(D_COL.C_CNT + (k * AD_COL.C_CNT) + AD_COL.C_ACC_ID) = clsSub.GetValue(k)
            pdata(D_COL.C_CNT + (k * AD_COL.C_CNT) + AD_COL.C_ACC_CODE) = clsSub.GetValue(k)
            pdata(D_COL.C_CNT + (k * AD_COL.C_CNT) + AD_COL.C_USE_AMT) = clsSub.GetValue(k)
         Next k
         
         mCArray_D.Add pdata
      Next i
   End With
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim i As Long, k As Long, m As Long
   
   Dim strAdjust As String
   Dim strFormat As String
   Dim strprint As String
   
   Dim sTmpOrg As String
   Dim sOrgFullCode As String
   Dim sSendNo As String
   Dim iColStartIdx As Integer
   
   Dim dYmRemainAmt As Double
   
   Dim dTotalBbAmt As Double
   Dim dTotalReturnAmt As Double
   Dim dTotalTransferAmt As Double
   Dim dTotalUseAmt() As Double
   Dim dTotalRemainAmt As Double

   Operate = False
   
   With mvsp
      HEAD_FORMAT = "<0|^100|>0;"
      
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

      For i = 1 To mCArray_D.ItemCount
         If mCArray_D(i, D_COL.C_DATA_GROUP) = "S" Then
            sOrgFullCode = ""
         Else
            sOrgFullCode = Format_Org(mCArray_D(i, D_COL.C_ORG_FULLCODE))
         End If
         If Len(mCArray_D(i, D_COL.C_MIN_SEND_NO)) = 0 Or Len(mCArray_D(i, D_COL.C_MAX_SEND_NO)) = 0 Then
            sSendNo = ""
         ElseIf mCArray_D(i, D_COL.C_MIN_SEND_NO) = mCArray_D(i, D_COL.C_MAX_SEND_NO) Then
            sSendNo = mCArray_D(i, D_COL.C_MIN_SEND_NO)
         Else
            sSendNo = mCArray_D(i, D_COL.C_MIN_SEND_NO) & " - " & mCArray_D(i, D_COL.C_MAX_SEND_NO)
         End If
         
         strFormat = "^2|<5|^2|>4"
         strprint = "" & sOrgFullCode _
                                & "|" & mCArray_D(i, D_COL.C_ORG_NAME) _
                                & "|" & sSendNo _
                                & "|" & Format_Money(mCArray_D(i, D_COL.C_BRANCH_BUDGET_AMT))
         
         dTotalBbAmt = val(mCArray_D(i, D_COL.C_BRANCH_BUDGET_AMT))
         dTotalReturnAmt = 0
         dTotalTransferAmt = 0
'         dTotalUseAmt = 0
         dTotalRemainAmt = 0
         
         dYmRemainAmt = val(mCArray_D(i, D_COL.C_BRANCH_BUDGET_AMT))
         
         ReDim dTotalUseAmt(mCArray_AH.ItemCount) As Double
         For k = 0 To mCArray_M.ItemCount - 1
            strFormat = strFormat & "|>4|>4"
            strprint = strprint & "|" & Format_Money(mCArray_D(i + k, D_COL.C_RETURN_AMT)) _
                                            & "|" & Format_Money(mCArray_D(i + k, D_COL.C_TRANSFER_AMT))
            
            dYmRemainAmt = dYmRemainAmt + val(mCArray_D(i + k, D_COL.C_RETURN_AMT)) + val(mCArray_D(i + k, D_COL.C_TRANSFER_AMT))
            
            dTotalReturnAmt = dTotalReturnAmt + val(mCArray_D(i + k, D_COL.C_RETURN_AMT))
            dTotalTransferAmt = dTotalTransferAmt + val(mCArray_D(i + k, D_COL.C_TRANSFER_AMT))
            
            For m = 0 To mCArray_AH.ItemCount - 1
               iColStartIdx = D_COL.C_CNT + (m * AD_COL.C_CNT)
               strFormat = strFormat & "|>4"
               strprint = strprint & "|" & Format_Money(mCArray_D(i + k, iColStartIdx + AD_COL.C_USE_AMT))
               
               dTotalUseAmt(m) = dTotalUseAmt(m) + val(mCArray_D(i + k, iColStartIdx + AD_COL.C_USE_AMT))
               dYmRemainAmt = dYmRemainAmt - val(mCArray_D(i + k, iColStartIdx + AD_COL.C_USE_AMT))
            Next m
            
            strFormat = strFormat & "|>4"
            strprint = strprint & "|" & Format_Money(CStr(dYmRemainAmt))
         Next k

         i = i + mCArray_M.ItemCount - 1
         dTotalRemainAmt = dTotalBbAmt + dTotalReturnAmt + dTotalTransferAmt

         strFormat = strFormat & "|>4|>4"
         strprint = strprint & "|" & Format_Money(CStr(dTotalReturnAmt)) & "|" & Format_Money(CStr(dTotalTransferAmt))
         
         For m = 0 To mCArray_AH.ItemCount - 1
            strFormat = strFormat & "|>4"
            strprint = strprint & "|" & Format_Money(CStr(dTotalUseAmt(m)))
            
            dTotalRemainAmt = dTotalRemainAmt - dTotalUseAmt(m)
         Next m
         
         strFormat = strFormat & "|>4;"
         strprint = strprint & "|" & Format_Money(CStr(dTotalRemainAmt))
         
         Call .AddTable(strFormat, "", strprint, mCol())
         
         
      Next i

       isLastPage = True
       
      .EndDoc
      
        Call PrintOverlayPageNo(mvsp)
      
      End With

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function





