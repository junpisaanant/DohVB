VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR126"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements clsReport

Private Const SCREEN_ID = "ACCR126"
Private Const TITLE_NAME As String = "สรุปโอนขายบิล"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT As String
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1

Private mCArray_D As CgrdArray
Private mCArray_M As CgrdArray

Private mExcel As Object
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private MODULE_NAME As String
Dim strPrint As String
Dim mCol() As Long

Private mRemainAmt As String

Private mBlnExportFileOnly As Boolean

Private Enum ECOL
   C_CODE = 0
   C_NAME
   C_COUNT
End Enum

Private Enum GCOL
   C_ORG_ID = 0
   C_ORG_CODE
   C_ORG_NAME
   C_EXP_CODE
   C_EXP_AMT
   C_COUNT
End Enum

Private Sub Class_Initialize()
On Error GoTo ErrHandle

    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    mBlnExportFileOnly = True
    
    Set mCArray_D = New CgrdArray
    Set mCArray_M = New CgrdArray
    
    Call mCArray_D.init(GCOL.C_COUNT)
    Call mCArray_M.init(ECOL.C_COUNT)
    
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

Private Sub mvsp_EndPage()
On Error GoTo ErrHandle

      Call PrintFooterGlobal(mvsp, SCREEN_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strBudget As String
   Dim strDate As String
   Dim pCol() As Long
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
       
      strFormat = "สรุปโอนขายบิล" & _
                  IIf(mParam("SEND_NO") = "", "", " งวดที่ " & mParam("SEND_NO")) & " " & _
                  " ปี " & mParam("BUDGET_YEAR")
                  
      sHeader1 = strFormat
      sHeader2 = ""
      sHeader3 = ""
      
      Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<20|^60|>20;")

'      Call PrintHeaderGlobal(mvsp, strFormat, "", "", , , , , , , , True)
      Call PrintHeader

      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold


   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim pCol() As Long
Dim tbdTemp As TableBorderSettings

Dim strAdj As String
Dim strFormat As String
Dim strPrint As String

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
         strPrint = "รหัส|หน่วยงาน"
         strFormat = "^2|^5"
      
         For i = 1 To mCArray_M.ItemCount
         
            strFormat = strFormat & "|^4"
            strPrint = strPrint & "|" & mCArray_M(i, ECOL.C_NAME)
            strAdj = strAdj & "|0.90"
         
         Next i
         
         strAdj = strAdj & "|"
         strFormat = strFormat & "|^4;"
         strPrint = strPrint & "|รวมทั้งสิ้น"
         
         Call .AddTable_MAdj(strFormat, strPrint, mCol(), strAdj)
            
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
Dim sServiceName As String

Dim cls As clsPipeData
Dim i As Long
Dim RowCount_M As Long
Dim Rowcount_D As Long

   GetData = False
   
   sServiceName = "A1_RepACCR126"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SEND_NO", mParam("SEND_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COND_TYPE", mParam("COND_TYPE")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, errcode) Then GoTo BEFORE_EXIT
   
   RowCount_M = val(SASDGetValue(gSaSc, lngSout, "M_RCNT"))
   Rowcount_D = val(SASDGetValue(gSaSc, lngSout, "D_RCNT"))
   
   Set cls = New clsPipeData
   ReDim pData(ECOL.C_COUNT) As String
   
   With cls
      
      Call .init(gSaSc, columnpipe, RowCount_M, ECOL.C_COUNT, lngSout)
      Call .SetValue(ECOL.C_CODE, "M_EXP_CODE")
      Call .SetValue(ECOL.C_NAME, "M_EXP_NAME")
      
      For i = 0 To RowCount_M - 1
         pData(ECOL.C_CODE) = .GetValue(ECOL.C_CODE)
         pData(ECOL.C_NAME) = .GetValue(ECOL.C_NAME)
         
         mCArray_M.Add pData
      Next i
   
   End With
   
   Set cls = New clsPipeData
   ReDim pData(GCOL.C_COUNT) As String
   
   With cls
   
      Call .init(gSaSc, columnpipe, Rowcount_D, GCOL.C_COUNT, lngSout)
      Call .SetValue(GCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(GCOL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(GCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(GCOL.C_EXP_CODE, "EXP_CODE")
      Call .SetValue(GCOL.C_EXP_AMT, "EXP_AMT")
      
      For i = 0 To Rowcount_D - 1
      
         pData(GCOL.C_ORG_ID) = .GetValue(GCOL.C_ORG_ID)
         pData(GCOL.C_ORG_CODE) = .GetValue(GCOL.C_ORG_CODE)
         pData(GCOL.C_ORG_NAME) = .GetValue(GCOL.C_ORG_NAME)
         pData(GCOL.C_EXP_CODE) = .GetValue(GCOL.C_EXP_CODE)
         pData(GCOL.C_EXP_AMT) = .GetValue(GCOL.C_EXP_AMT)

         mCArray_D.Add pData
      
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
Dim i As Long, j As Long

Dim strAdjust As String
Dim strFormat As String
Dim strPrint As String

Dim dTotalAmtByOrg As Double

   Operate = False
   
   With mvsp
   
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      
      If mBlnExportFileOnly Then
         .ForcePrintData = False
         .ForceExportData = True
      End If
   
'      If Not GetData(Errcode) Then Exit Function
      Call GetData(errcode)
      
      .StartDoc (True)
   
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll

         For i = 1 To mCArray_D.ItemCount
      
            strAdjust = "|0.90"
            strPrint = "" & mCArray_D(i, GCOL.C_ORG_CODE) & "|" & mCArray_D(i, GCOL.C_ORG_NAME)
            strFormat = "^2|<5"
            
            dTotalAmtByOrg = 0
      
            For j = 1 To mCArray_M.ItemCount
            
               strFormat = strFormat & "|>4"
               strPrint = strPrint & "|" & Format_Money(mCArray_D(i + (j - 1), GCOL.C_EXP_AMT))
               strAdjust = strAdjust & "|"
               
               dTotalAmtByOrg = dTotalAmtByOrg + val(mCArray_D(i + (j - 1), GCOL.C_EXP_AMT))
            
            Next j
            
            i = i + mCArray_M.ItemCount - 1
               
            strAdjust = strAdjust & "|"
            strFormat = strFormat & "|>4;"
            strPrint = strPrint & "|" & Format_Money(CStr(dTotalAmtByOrg))
            
            If dTotalAmtByOrg > 0 Then
               Call .AddTable_MAdj(strFormat, strPrint, mCol(), strAdjust)
            End If
            
         Next i

      .EndDoc
      
      End With

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function
