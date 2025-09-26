VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR130"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements clsReport

Private Const MODULE_NAME = "clsRptACCR130"
Private Const SCREEN_ID = "ACCR130"
Private Const TITLE_NAME = "รายงานการเบิกจ่ายเงินทุนหมุนเวียน"
Private Const C_ORIENTATION = orLandscape

Private mCArray As CgrdArray
Private mCArray_A As CgrdArray
Private mCArray_D As CgrdArray
Private mCArray_M As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private mBlnExportFileOnly As Boolean
Private formatDetail As String
Dim Rowcount As Integer
Dim rowCount_A As Integer
Dim rowCount_D As Integer
Dim rowCount_M As Integer

Dim tmpi As Long
Dim tmphead As String
Dim iHeader As Integer

Private Enum COL_DATA
    ACCU_DEBIT_AMT
    BUDGET_AMT
    ORG_ID
    ORG_ID_PARENT
    ORG_CENTER
    Org_Code
    Org_Name
    Org_SubCode
    ORG_TASK
    ORG_TYPE_CODE
    COL_COUNT
End Enum

Private Enum COL_A
    A_ACC_ID
    A_ACC_CODE
    A_ACC_NAME
    A_EXP_ID
    COL_A_COUNT
End Enum

Private Enum COL_D
    D_DEBIT_AMT
    D_EXP_ID
    D_ORG_ID
    COL_D_COUNT
End Enum

Private Enum COL_M
    M_BUDGET_TYPE
    M_EXP_ID
    M_EXP_CODE
    M_EXP_NAME
    M_EXP_GROUP_ID
    M_EXP_GROUP_NAME
    COL_M_COUNT
End Enum

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    mBlnExportFileOnly = True
    
    Set mCArray = New CgrdArray
    Set mCArray_A = New CgrdArray
    Set mCArray_D = New CgrdArray
    Set mCArray_M = New CgrdArray
    
    Call mCArray.init(COL_DATA.COL_COUNT)
    Call mCArray_A.init(COL_A.COL_A_COUNT)
    Call mCArray_D.init(COL_D.COL_D_COUNT)
    Call mCArray_M.init(COL_M.COL_M_COUNT)
    
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Set mCArray = Nothing
   Set mCArray_A = Nothing
   Set mCArray_D = Nothing
   Set mCArray_M = Nothing
   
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

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
End Property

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
   
BEFORE_EXIT:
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
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
End Sub

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle

   Dim pCol() As Long
   Dim tblBorder As TableBorderSettings
   Dim intFSize As Integer
   Dim blnFBold As Boolean
   Dim strMonthYear As String
   Dim strCenterLine1 As String
   
   With mvsp
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP
      strMonthYear = ShortMonthTH(mParam("BUDGET_MONTH"))
      If (mParam("BUDGET_MONTH") = "10" Or mParam("BUDGET_MONTH") = "11" Or mParam("BUDGET_MONTH") = "12") Then
         strMonthYear = strMonthYear & " " & (Mid$(mParam("BUDGET_YEAR"), 3, 2) - 1)
      Else
         strMonthYear = strMonthYear & " " & Mid$(mParam("BUDGET_YEAR"), 3, 2)
      End If

      strCenterLine1 = TITLE_NAME & " ประจำเดือน " & strMonthYear
      Call PrintReportHeader(mvsp, pCenterLine1:=strCenterLine1, pHeaderSize1:=.FontSize)

      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle
   
   Const FIX_COL As Integer = 6
   
   Dim pCol() As Long
   Dim tbdTemp As TableBorderSettings
   Dim fbTemp As Boolean
   Dim strTmp As String
   Dim strPrint  As String
   Dim strPrint_2 As String
   Dim formatTable As String
   Dim formatAdjust As String
   Dim i As Long
   Dim j As Long
   If Not mblnPrintHeader Then Exit Sub
   
   formatTable = "^7|^20|^11|^11|"
   formatAdjust = "||||"
   strTmp = "||||"
   strPrint_2 = ""
   strPrint = "รหัส|หน่วยงาน|โอนขายบิล|เบิกจ่ายสะสม|"
   With mvsp
   
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      
      tbdTemp = .TableBorder
      fbTemp = .FontBold

      For i = 0 To rowCount_M - 1
            For j = 0 To rowCount_A - 1
                If mCArray_A(j + 1, COL_A.A_EXP_ID) = mCArray_M(i + 1, COL_M.M_EXP_ID) Then
                    strPrint_2 = strPrint_2 & mCArray_A(j + 1, COL_A.A_ACC_CODE) & ","
                End If
            Next j
            
            If strPrint_2 <> "" Then
                strPrint_2 = Mid$(strPrint_2, 1, Len(strPrint_2) - 1)
                strPrint_2 = "(" & strPrint_2 & ")"
            End If
                 
            formatTable = formatTable & "^10|"
            formatAdjust = formatAdjust & "0.95|"
            strTmp = strTmp & "|"
            strPrint = strPrint & mCArray_M(i + 1, COL_M.M_EXP_NAME) & vbCrLf & strPrint_2 & "|"
            strPrint_2 = ""
      Next i
      
      strPrint = strPrint & "รวม|คงเหลือ|"
      strTmp = strTmp & "||"
      formatTable = formatTable & "^11|^11|"
      strPrint = strPrint & "||"
      formatAdjust = formatAdjust & "0.95|0.95|"
      
      .FontBold = True
      .TableBorder = tbAll
      .StartTable
      formatDetail = formatTable
      Call .AddTable_MAdj(formatTable, strTmp, pCol(), "")
      Call .AddTable_MAdj(formatTable, strPrint, pCol(), formatAdjust)
      
      Call .TableCell(FIX_COL + rowCount_M, tcColSpan, 1, 1, 1, FIX_COL + rowCount_M)
      Call .TableCell(taCenterMiddle, tcAlign, 1, 1)
      
      .EndTable
      .TableBorder = tbdTemp
      .FontBold = fbTemp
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
Dim pData() As String
Dim cls As clsPipeData
Dim cls_A As clsPipeData
Dim cls_D As clsPipeData
Dim cls_M As clsPipeData

Dim i As Long

    GetData = False
    
    Set cls = New clsPipeData
    Set cls_A = New clsPipeData
    Set cls_D = New clsPipeData
    Set cls_M = New clsPipeData
   
    sServiceName = "A1_RepACCR130"

    lngSin = gSaSc.SASDAlloc
    If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
     
    If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, lngSin, "BUDGET_MONTH", mParam("BUDGET_MONTH")) Then GoTo BEFORE_EXIT
   
    If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
    If Not SASDShow_Return_Get(gSaSc, lngSout, errcode) Then GoTo BEFORE_EXIT
   
    Rowcount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
    rowCount_A = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT_A"))
    rowCount_D = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT_D"))
    rowCount_M = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT_M"))
    Call cls.init(gSaSc, columnpipe, Rowcount, COL_DATA.COL_COUNT, lngSout)
    Call cls_A.init(gSaSc, columnpipe, rowCount_A, COL_A.COL_A_COUNT, lngSout)
    Call cls_D.init(gSaSc, columnpipe, rowCount_D, COL_D.COL_D_COUNT, lngSout)
    Call cls_M.init(gSaSc, columnpipe, rowCount_M, COL_M.COL_M_COUNT, lngSout)
    
    '****************** Data ***********************************
    Call cls.SetValue(COL_DATA.ACCU_DEBIT_AMT, "ACCU_DEBIT_AMT")
    Call cls.SetValue(COL_DATA.BUDGET_AMT, "BUDGET_AMT")
    Call cls.SetValue(COL_DATA.ORG_ID, "ORG_ID")
    Call cls.SetValue(COL_DATA.ORG_ID_PARENT, "ORG_ID_PARENT")
    Call cls.SetValue(COL_DATA.ORG_CENTER, "ORG_CENTER")
    Call cls.SetValue(COL_DATA.Org_Code, "ORG_CODE")
    Call cls.SetValue(COL_DATA.Org_Name, "ORG_NAME")
    Call cls.SetValue(COL_DATA.Org_SubCode, "ORG_SUBCODE")
    Call cls.SetValue(COL_DATA.ORG_TASK, "ORG_TASK")
    Call cls.SetValue(COL_DATA.ORG_TYPE_CODE, "ORG_TYPE_CODE")
    ReDim pData(COL_DATA.COL_COUNT) As String
    For i = 0 To Rowcount - 1
        pData(COL_DATA.ACCU_DEBIT_AMT) = cls.GetValue(COL_DATA.ACCU_DEBIT_AMT)
        pData(COL_DATA.BUDGET_AMT) = cls.GetValue(COL_DATA.BUDGET_AMT)
        pData(COL_DATA.ORG_ID) = cls.GetValue(COL_DATA.ORG_ID)
        pData(COL_DATA.ORG_ID_PARENT) = cls.GetValue(COL_DATA.ORG_ID_PARENT)
        pData(COL_DATA.ORG_CENTER) = cls.GetValue(COL_DATA.ORG_CENTER)
        pData(COL_DATA.Org_Code) = cls.GetValue(COL_DATA.Org_Code)
        pData(COL_DATA.Org_Name) = cls.GetValue(COL_DATA.Org_Name)
        pData(COL_DATA.Org_SubCode) = cls.GetValue(COL_DATA.Org_SubCode)
        pData(COL_DATA.ORG_TASK) = cls.GetValue(COL_DATA.ORG_TASK)
        pData(COL_DATA.ORG_TYPE_CODE) = cls.GetValue(COL_DATA.ORG_TYPE_CODE)
        mCArray.Add pData
    Next i
    '****************** A Data *********************************
    Call cls_A.SetValue(COL_A.A_ACC_ID, "A_ACC_ID")
    Call cls_A.SetValue(COL_A.A_ACC_CODE, "A_ACC_CODE")
    Call cls_A.SetValue(COL_A.A_ACC_NAME, "A_ACC_NAME")
    Call cls_A.SetValue(COL_A.A_EXP_ID, "A_EXP_ID")
    ReDim pData(COL_A.COL_A_COUNT) As String
    For i = 0 To rowCount_A - 1
        pData(COL_A.A_ACC_ID) = cls_A.GetValue(COL_A.A_ACC_ID)
        pData(COL_A.A_ACC_CODE) = cls_A.GetValue(COL_A.A_ACC_CODE)
        pData(COL_A.A_ACC_NAME) = cls_A.GetValue(COL_A.A_ACC_NAME)
        pData(COL_A.A_EXP_ID) = cls_A.GetValue(COL_A.A_EXP_ID)
        mCArray_A.Add pData
    Next i
    '****************** D Data *********************************
    Call cls_D.SetValue(COL_D.D_DEBIT_AMT, "D_DEBIT_AMT")
    Call cls_D.SetValue(COL_D.D_EXP_ID, "D_EXP_ID")
    Call cls_D.SetValue(COL_D.D_ORG_ID, "D_ORG_ID")
    ReDim pData(COL_D.COL_D_COUNT) As String
    For i = 0 To rowCount_D - 1
        pData(COL_D.D_DEBIT_AMT) = cls_D.GetValue(COL_D.D_DEBIT_AMT)
        pData(COL_D.D_EXP_ID) = cls_D.GetValue(COL_D.D_EXP_ID)
        pData(COL_D.D_ORG_ID) = cls_D.GetValue(COL_D.D_ORG_ID)
        mCArray_D.Add pData
    Next i
    '****************** M Data *********************************
    Call cls_M.SetValue(COL_M.M_BUDGET_TYPE, "M_BUDGET_TYPE")
    Call cls_M.SetValue(COL_M.M_EXP_ID, "M_EXP_ID")
    Call cls_M.SetValue(COL_M.M_EXP_CODE, "M_EXP_CODE")
    Call cls_M.SetValue(COL_M.M_EXP_NAME, "M_EXP_NAME")
    Call cls_M.SetValue(COL_M.M_EXP_GROUP_ID, "M_EXP_GROUP_ID")
    Call cls_M.SetValue(COL_M.M_EXP_GROUP_NAME, "M_EXP_GROUP_NAME")
    ReDim pData(COL_M.COL_M_COUNT) As String
    For i = 0 To rowCount_M - 1
        pData(COL_M.M_BUDGET_TYPE) = cls_M.GetValue(COL_M.M_BUDGET_TYPE)
        pData(COL_M.M_EXP_ID) = cls_M.GetValue(COL_M.M_EXP_ID)
        pData(COL_M.M_EXP_CODE) = cls_M.GetValue(COL_M.M_EXP_CODE)
        pData(COL_M.M_EXP_NAME) = cls_M.GetValue(COL_M.M_EXP_NAME)
        pData(COL_M.M_EXP_GROUP_ID) = cls_M.GetValue(COL_M.M_EXP_GROUP_ID)
        pData(COL_M.M_EXP_GROUP_NAME) = cls_M.GetValue(COL_M.M_EXP_GROUP_NAME)
        mCArray_M.Add pData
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

Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long, j As Long, k As Long
Dim markJ As Long, markM As Long

Dim pCol() As Long
Dim strPrint As String
Dim dataEx As String
Dim formatEx As String
Dim sumData() As Double
Dim sumAllData() As Double
Dim sum() As Double
Dim sumRow As Double
Dim remainRow As Double
Dim sumBudget As Double
Dim sumACDebit As Double
Dim haveExData As Boolean
Dim curParent As String
Dim strType As String
Dim tmpData As String
Dim tmpSumBudget As String
Dim tmpACDebit As String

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
        
      If Not GetData(errcode) Then GoTo BEFORE_EXIT

      
      .StartDoc (True)
   
        .FontName = G_FONTNAMEDETAIL
        .FontSize = G_FONTSIZEDETAIL
        .FontBold = G_FONTBOLDDETAIL
        .TableBorder = tbAll
        
        For i = 1 To rowCount_M
            formatEx = formatEx & "|"
        Next i
        
        ReDim sumAllData(1 To (rowCount_M + 4))
        
        markJ = 1
        For i = 1 To Rowcount
            strType = mCArray(i, COL_DATA.ORG_TYPE_CODE)
            If strType = "R" Then
                curParent = mCArray(i, COL_DATA.ORG_ID)
                sumBudget = 0
                sumACDebit = 0
                ReDim sum(1 To 2)
                ReDim sumData(1 To rowCount_M)
            ElseIf strType = "C" Or strType = "B" Then
                If mCArray(i - 1, COL_DATA.ORG_TYPE_CODE) = "R" Or _
                   mCArray(i - 1, COL_DATA.ORG_TYPE_CODE) = "P" Then
                    sumBudget = 0
                    sumACDebit = 0
                    ReDim sum(1 To 2)
                    ReDim sumData(1 To rowCount_M)
                End If
            End If
            
            haveExData = False
            strPrint = ""
            tmpData = ""
            sumRow = 0
            remainRow = 0
            
            strPrint = strPrint & mCArray(i, COL_DATA.Org_Code) & "|" & _
                       mCArray(i, COL_DATA.Org_Name) & "|" & _
                       mCArray(i, COL_DATA.BUDGET_AMT) & "|" & _
                       mCArray(i, COL_DATA.ACCU_DEBIT_AMT) & "|"
            sumBudget = sumBudget + val(mCArray(i, COL_DATA.BUDGET_AMT))
            sumACDebit = sumACDebit + val(mCArray(i, COL_DATA.ACCU_DEBIT_AMT))
            
            remainRow = val(mCArray(i, COL_DATA.BUDGET_AMT)) - val(mCArray(i, COL_DATA.ACCU_DEBIT_AMT))
            
            
            markM = 1
            For j = markJ To rowCount_D
                If mCArray(i, COL_DATA.ORG_ID) = mCArray_D(j, COL_D.D_ORG_ID) Then
                    For k = markM To rowCount_M
                        markM = markM + 1
                        If mCArray_D(j, COL_D.D_EXP_ID) = mCArray_M(k, COL_M.M_EXP_ID) Then
                            strPrint = strPrint & mCArray_D(j, COL_D.D_DEBIT_AMT) & "|"
                            sumData(k) = sumData(k) + val(mCArray_D(j, COL_D.D_DEBIT_AMT))
                            sumRow = sumRow + val(mCArray_D(j, COL_D.D_DEBIT_AMT))
                            If mCArray_D(j + 1, COL_D.D_ORG_ID) = mCArray(i, COL_DATA.ORG_ID) Then Exit For
                        Else
                            strPrint = strPrint & "|"
                        End If
                    Next k
                    markJ = markJ + 1
                    haveExData = True
                End If
            Next j
            
            remainRow = remainRow - sumRow
            sum(1) = sum(1) + sumRow
            sum(2) = sum(2) + remainRow
            
            If sumRow <> 0 Then
                tmpData = tmpData & sumRow & "|"
            Else
                tmpData = tmpData & "" & "|"
            End If
            
            If remainRow <> 0 Then
                tmpData = tmpData & remainRow & "|"
            Else
                tmpData = tmpData & "" & "|"
            End If
            
            If Not haveExData Then
                strPrint = strPrint & formatEx & tmpData
            Else
                strPrint = strPrint & tmpData
            End If
                     
            Call .AddTable_MAdj(formatDetail, strPrint, pCol(), "")
            
            If mCArray(i + 1, COL_DATA.ORG_ID_PARENT) <> curParent Then
                If mCArray(i + 1, COL_DATA.ORG_TYPE_CODE) = "R" Then
                    
                    If mCArray(i + 1, COL_DATA.ORG_TASK) = "M" Then
                        strPrint = GetTextSum(False, "รวมเป็นเงิน", sumBudget, sumACDebit, sumData, sumAllData, sum)
                        Call .AddTable_MAdj(formatDetail, strPrint, pCol(), "")
                    ElseIf mCArray(i + 1, COL_DATA.ORG_TASK) = "S" Then
                        strPrint = GetTextSum(False, "รวมของงานก่อสร้าง (2)", sumBudget, sumACDebit, sumData, sumAllData, sum)
                        Call .AddTable_MAdj(formatDetail, strPrint, pCol(), "")
                        strPrint = GetTextSum(True, "รวม (1)+(2)", sumBudget, sumACDebit, sumData, sumAllData, sum)
                        Call .AddTable_MAdj(formatDetail, strPrint, pCol(), "")
                    End If
             
                ElseIf mCArray(i + 1, COL_DATA.ORG_TYPE_CODE) = "B" Or _
                       mCArray(i + 1, COL_DATA.ORG_TYPE_CODE) = "C" Then
                       
                    If mCArray(i, COL_DATA.ORG_TYPE_CODE) = "R" Or _
                       mCArray(i, COL_DATA.ORG_TYPE_CODE) = "P" Then
                        strPrint = GetTextSum(False, "รวมเป็นเงิน", sumBudget, sumACDebit, sumData, sumAllData, sum)
                        Call .AddTable_MAdj(formatDetail, strPrint, pCol(), "")
                        strPrint = GetTextSum(True, "รวมของงานบำรุงทาง (1)", sumBudget, sumACDebit, sumData, sumAllData, sum)
                        Call .AddTable_MAdj(formatDetail, strPrint, pCol(), "")
                    End If
                Else
                    strPrint = GetTextSum(False, "", sumBudget, sumACDebit, sumData, sumAllData, sum)
                End If
            End If
            
        Next i
             
        strPrint = GetTextSum(True, "รวมทั้งหมด", sumBudget, sumACDebit, sumData, sumAllData, sum)
        Call .AddTable_MAdj(formatDetail, strPrint, pCol(), "")
         
      .EndDoc
      
      End With

   Operate = True

BEFORE_EXIT:
   mvsp.CloseSaveFile
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Public Function GetTextSum(ByVal ALL As Boolean, ByVal strText As String, ByVal sumBudget As Double, ByVal sumACDebit As Double, ByRef sumData() As Double, ByRef sumAllData() As Double, ByRef sum() As Double) As String
On Error GoTo ErrHandle
    
    Dim i As Long
    Dim strPrint As String
    Dim dataEx As String
    Dim tmpData As String
    Dim tmpSumBudget As String
    Dim tmpACDebit As String
    
    If Not ALL Then
        For i = 1 To UBound(sumData)
            tmpData = ""
            If sumData(i) <> 0 Then
                tmpData = sumData(i)
            Else
               tmpData = "-"
            End If
            dataEx = dataEx & tmpData & "|"
                    
            sumAllData(i + 2) = sumAllData(i + 2) + sumData(i)
        Next i
        
        For i = 1 To UBound(sum)
            tmpData = ""
            If sum(i) <> 0 Then
                tmpData = sum(i)
            Else
               tmpData = "-"
            End If
            dataEx = dataEx & tmpData & "|"
                    
            sumAllData(UBound(sumData) + i + 2) = sumAllData(UBound(sumData) + i + 2) + sum(i)
        Next i
        
        tmpSumBudget = ""
        sumAllData(1) = sumAllData(1) + sumBudget
        If sumBudget <> 0 Then
            tmpSumBudget = sumBudget
        Else
            tmpSumBudget = "-"
        End If
                
        tmpACDebit = ""
        sumAllData(2) = sumAllData(2) + sumACDebit
        If sumACDebit <> 0 Then
            tmpACDebit = sumACDebit
        Else
        tmpACDebit = "-"
        End If
                
        strPrint = "|" & strText & " |" & tmpSumBudget & "|" & _
                   tmpACDebit & "|" & dataEx
    Else
        For i = 1 To UBound(sumAllData)
            tmpData = ""
            If sumAllData(i) <> 0 Then
                tmpData = sumAllData(i)
            Else
                tmpData = "-"
            End If
            dataEx = dataEx & tmpData & "|"
        Next i
        strPrint = "|" & strText & " |" & dataEx
    End If
    
    GetTextSum = strPrint
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetTextSum")
   Err.Raise gErrhandler.LastErrNo, "GetTextSum", gErrhandler.LastErrMsg
End Function





