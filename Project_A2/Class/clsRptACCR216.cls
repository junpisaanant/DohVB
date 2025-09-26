VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR216"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements clsReport

Private Const TITLE_NAME As String = "รายงานสรุปรายได้ค่าเช่าเครื่องจักรกล ประจำปีงบประมาณ"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1

Private mArray As CgrdArray
Private mCArray_D As CgrdArray
Private mCArray_H As CgrdArray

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

Private Enum HCOL
   C_CODE = 0
   C_NAME
   C_CNT
End Enum

Private Enum DCOL
   C_ORG_CODE
   C_ORG_NAME
   C_INV_AMT
   C_RV_AMT
   C_DIF_AMT
   C_ORG_PARENT_CODE
   C_ORG_TASK_NAME
   C_ORG_TASK_CODE
   C_COL_YEAR
   C_COL_MONTH
   C_COUNT
End Enum

Private Sub Class_Initialize()
On Error GoTo ErrHandle

    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    mBlnExportFileOnly = True
    
    Set mCArray_H = New CgrdArray
    Set mCArray_D = New CgrdArray
    
    Call mCArray_H.Init(HCOL.C_CNT)
    Call mCArray_D.Init(DCOL.C_COUNT)
    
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
Dim colName As String

Dim i As Long

   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
   
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = True
      .TableBorder = tbAll
      
      tbdTemp = .TableBorder
      
      .StartTable
        strAdj = "|"
        strFormat = "^2|^5"
        strprint = "รหัส|หน่วยงาน"
        
        For i = 1 To mCArray_H.ItemCount
            colName = mCArray_H(i, HCOL.C_NAME)
            
            strFormat = strFormat & "|^4|^4|^4"
            strprint = strprint & "|แจ้งหนี้ค่าเช่า " & colName & "|รับเงินค่าเช่า " & colName & "|ผลต่าง " & colName
            strAdj = strAdj & "|0.90|0.90|0.90"
         
         Next i
        
         strAdj = strAdj & "|||"
         strFormat = strFormat & "|^4|^4|^4;"
         strprint = strprint & "|รวมแจ้งหนี้ค่าเช่า|รวมรับเงินค่าเช่า|รวมผลต่าง (-เกิน/+ขาด)"
        Call .AddTable_MAdj(strFormat, strprint, mCol(), strAdj)
            
      .EndTable

   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

'Private Function ClearArray(ByRef pdata() As Double) As Boolean
'On Error GoTo ErrHandle
'
'   ClearArray = False
'   Dim i As Integer
'   For i = 1 To 12
'      pdata(i) = 0
'   Next i
'
'   ClearArray = True
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "ClearArray")
'   err.Raise gErrhandler.LastErrNo, "ClearArray", gErrhandler.LastErrMsg
'End Function

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
    Dim lngSin As Long
    Dim lngSout As Long
    Dim rowCount_H As Long
    Dim rowCount_D As Long
    Dim cls As clsPipeData
    Dim i As Long

   Dim newOrgParent As String
   Dim oldOrgTask As String
   Dim newOrgTask As String
   Dim orgTaskCode As String
   
   GetData = False
  
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

    If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_FR", mParam("ORG_CODE_FR")) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_TO", mParam("ORG_CODE_TO")) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, lngSin, "RCP_DATE_FR", mParam("RCP_DATE_FR")) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, lngSin, "RCP_DATE_TO", mParam("RCP_DATE_TO")) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, lngSin, "RENT_MONTH_TYPE", mParam("RENT_MONTH_TYPE")) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, lngSin, "YEAR_MONTH_FR", mParam("YEAR_MONTH_FR")) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, lngSin, "YEAR_MONTH_TO", mParam("YEAR_MONTH_TO")) Then GoTo BEFORE_EXIT
    
    If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE_FR", mParam("DOC_DATE_FR")) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE_TO", mParam("DOC_DATE_TO")) Then GoTo BEFORE_EXIT
    
    If Not SASDAddVar(gSaSc, lngSin, "RENTER_TYPE", mParam("RENTER_TYPE")) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, lngSin, "RENTER_CODE_FR", mParam("RENTER_CODE_FR")) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, lngSin, "RENTER_CODE_TO", mParam("RENTER_CODE_TO")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A2_RepACCR216", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, errcode) Then GoTo BEFORE_EXIT
   

   rowCount_H = val(SASDGetValue(gSaSc, lngSout, "H_RCNT"))
   rowCount_D = val(SASDGetValue(gSaSc, lngSout, "D_RCNT"))
   
   'Get Header Column
   Set cls = New clsPipeData
   ReDim pdata(HCOL.C_CNT) As String
   
   With cls
      
      Call .Init(gSaSc, ColumnPipe, rowCount_H, HCOL.C_CNT, lngSout)
      Call .SetValue(HCOL.C_CODE, "COL_CODE")
      Call .SetValue(HCOL.C_NAME, "COL_NAME")
      
      For i = 0 To rowCount_H - 1
         pdata(HCOL.C_CODE) = .GetValue(HCOL.C_CODE)
         pdata(HCOL.C_NAME) = .GetValue(HCOL.C_NAME)
         
         mCArray_H.Add pdata
      Next i
   
   End With
   
   'Get Detail Data
   Set cls = New clsPipeData
   ReDim pdata(DCOL.C_COUNT) As String
   
   With cls
   
      Call .Init(gSaSc, ColumnPipe, rowCount_D, DCOL.C_COUNT, lngSout)
      Call .SetValue(DCOL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(DCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(DCOL.C_INV_AMT, "INV_AMT")
      Call .SetValue(DCOL.C_RV_AMT, "RV_AMT")
      Call .SetValue(DCOL.C_DIF_AMT, "DIF_AMT")
      Call .SetValue(DCOL.C_ORG_PARENT_CODE, "ORG_PARENT_CODE")
      Call .SetValue(DCOL.C_ORG_TASK_NAME, "ORG_TASK_NAME")
      Call .SetValue(DCOL.C_ORG_TASK_CODE, "ORG_TASK_CODE")
      Call .SetValue(DCOL.C_COL_YEAR, "COL_YEAR")
      Call .SetValue(DCOL.C_COL_MONTH, "COL_MONTH")
      
      For i = 0 To rowCount_D - 1
         
         pdata(DCOL.C_ORG_CODE) = .GetValue(DCOL.C_ORG_CODE)
         pdata(DCOL.C_ORG_NAME) = .GetValue(DCOL.C_ORG_NAME)
         pdata(DCOL.C_INV_AMT) = Format_Money(.GetValue(DCOL.C_INV_AMT))
         pdata(DCOL.C_RV_AMT) = Format_Money(.GetValue(DCOL.C_RV_AMT))
         pdata(DCOL.C_DIF_AMT) = Format_Money(.GetValue(DCOL.C_DIF_AMT))
         pdata(DCOL.C_ORG_PARENT_CODE) = newOrgParent
         pdata(DCOL.C_ORG_TASK_NAME) = newOrgTask
         pdata(DCOL.C_ORG_TASK_CODE) = orgTaskCode
         pdata(DCOL.C_COL_YEAR) = .GetValue(DCOL.C_COL_YEAR)
         pdata(DCOL.C_COL_MONTH) = .GetValue(DCOL.C_COL_MONTH)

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
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long, j As Long

Dim strAdjust As String
Dim strFormat As String
Dim strprint As String

Dim dTotalInvAmt As Double
Dim dTotalRvAmt As Double
Dim dTotalDifAmt As Double

   Operate = False
   
   With mvsp
      HEAD_FORMAT = "<0|^100|>0;"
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

         For i = 1 To mCArray_D.ItemCount
      
            strAdjust = "|0.90"
            strprint = "" & mCArray_D(i, DCOL.C_ORG_CODE) & "|" & mCArray_D(i, DCOL.C_ORG_NAME)
            strFormat = "^2|<5"
            
            dTotalInvAmt = 0
            dTotalRvAmt = 0
            dTotalDifAmt = 0
      
            For j = 1 To mCArray_H.ItemCount
            
               strFormat = strFormat & "|>4|>4|>4"
               strprint = strprint & "|" & mCArray_D(i + (j - 1), DCOL.C_INV_AMT) & "|" & mCArray_D(i + (j - 1), DCOL.C_RV_AMT) & "|" & mCArray_D(i + (j - 1), DCOL.C_DIF_AMT)
               strAdjust = strAdjust & "|||"
               
               dTotalInvAmt = dTotalInvAmt + val(Unformat_Money(mCArray_D(i + (j - 1), DCOL.C_INV_AMT)))
               dTotalRvAmt = dTotalRvAmt + val(Unformat_Money(mCArray_D(i + (j - 1), DCOL.C_RV_AMT)))
               dTotalDifAmt = dTotalDifAmt + val(Unformat_Money(mCArray_D(i + (j - 1), DCOL.C_DIF_AMT)))
               
            Next j
            
            i = i + mCArray_H.ItemCount - 1
               
            strAdjust = strAdjust & "|||"
            strFormat = strFormat & "|>4|>4|>4;"
            strprint = strprint & "|" & Format_Money(CStr(dTotalInvAmt)) & "|" & Format_Money(CStr(dTotalRvAmt)) & "|" & Format_Money(CStr(dTotalDifAmt))
            Call .AddTable_MAdj(strFormat, strprint, mCol(), strAdjust)
            
         Next i
         
      .EndDoc
      
      End With

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function




