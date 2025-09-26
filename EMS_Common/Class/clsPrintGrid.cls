VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsPrintGrid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private MODULE_NAME As String
Private SCREEN_ID As String
Private TITLE_NAME As String
Private C_ORIENTATION   As OrientationSettings
Private COLUMN_FORMAT   As String
Private DETAIL_FORMAT   As String
Private STR_HEADER   As String
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private grdData As GridEX
Private mGrid As CGridEX
Private mArray As CgrdArray
Private mColumn As String
Private mColumnAdj As String
Private mCondition As String
Private flagLastRec As Boolean
Private mOverlayY As Double
Private mBlnExportFileOnly As Boolean


Public Property Let set_CONDITION(val As String)
   mCondition = val
End Property
Public Property Let set_TITLE_NAME(val As String)
   TITLE_NAME = val
End Property
Public Property Let set_SCREEN_ID(val As String)
   SCREEN_ID = val
   MODULE_NAME = "clsRpt" & val
End Property
Public Property Let ColumnAdjust(val As String)
   mColumnAdj = val
End Property
Public Property Let ColumnFormat(val As String)
   mColumn = val
End Property
Public Property Set initGrid(val As CGridEX)
   Set mGrid = val
   Set mArray = mGrid.GArray
   Set grdData = mGrid.Grid
End Property

Public Property Let SET_ORIENTATION(val As OrientationSettings)
   C_ORIENTATION = val
End Property

Public Property Let ExportFileOnly(pData As Boolean)
   mBlnExportFileOnly = pData
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
    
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
On Error GoTo ErrHandle
  ' Set mCgrdArray = RHS
   
   Exit Property
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_CGridArray")
    Err.Raise gErrhandler.LastErrNo, "clsReport_CGridArray", gErrhandler.LastErrMsg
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

Public Property Set VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "VSPrinter", gErrhandler.LastErrMsg
End Property

Public Property Set clsReport_VSPrinter(RHS As SVSP)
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

   Call GenFormat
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

Private Function GenFormat()
On Error GoTo ErrHandle
Dim pcol() As Long
Dim count As Long
Dim column() As String
Dim i As Long
Dim alignment As String
   count = 0
   COLUMN_FORMAT = ""
   DETAIL_FORMAT = ""
   STR_HEADER = ""
   column = Split(mColumn, "|")
   ReDim pcol(1 To grdData.Columns.count) As Long
   For i = 1 To grdData.Columns.count
      If Not grdData.Columns(i).Visible Then GoTo NEXT_LOOP
      If UBound(column) >= i - 1 Then
         pcol(i) = val(column(i - 1))
      Else
         pcol(i) = grdData.Columns(i).Width
      End If
      COLUMN_FORMAT = COLUMN_FORMAT & "^" & pcol(i) & "|"
      
      If grdData.Columns(i).TextAlignment = jgexAlignCenter Then
         alignment = "^"
      ElseIf grdData.Columns(i).TextAlignment = jgexAlignLeft Then
         alignment = "<"
      ElseIf grdData.Columns(i).TextAlignment = jgexAlignRight Then
         alignment = ">"
      End If
      DETAIL_FORMAT = DETAIL_FORMAT & alignment & pcol(i) & "|"
      
      'If STR_HEADER <> "" Then STR_HEADER = STR_HEADER & "|"
      STR_HEADER = STR_HEADER & grdData.Columns(i).Caption & "|"
NEXT_LOOP:
   Next i
   
   COLUMN_FORMAT = COLUMN_FORMAT & ";"
   DETAIL_FORMAT = DETAIL_FORMAT & ";"
   STR_HEADER = STR_HEADER & ";"
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GenFormat")
   Err.Raise gErrhandler.LastErrNo, "GenFormat", gErrhandler.LastErrMsg
End Function
Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function


Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim strprint As String
Dim Row_Num As String
Dim pcol() As Long
Dim startY As Long
Dim COL As Long
   Operate = False

   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_SRH_MARGINTOP
      .MarginBottom = G_SRH_MARGINBOTTOM
      .MarginLeft = G_SRH_MARGINLEFT
      .MarginRight = G_SRH_MARGINRIGHT
      
      If mBlnExportFileOnly Then
         .ForcePrintData = False
         .ForceExportData = True
      End If
      
      flagLastRec = False
      .StartDoc

      .FontName = G_SRH_FONTNAMEDETAIL
      .FontSize = G_SRH_FONTSIZEDETAIL
      .FontBold = G_SRH_FONTBOLDDETAIL


       startY = mvsp.currentY
      .TableBorder = tbAll
   
      For i = 1 To mArray.ItemCount
         strprint = ""
         COL = 0
         For j = 0 To grdData.Columns.count - 1
            If Not grdData.Columns(j + 1).Visible Then GoTo NEXT_LOOP2
            If COL > 0 Then strprint = strprint & "|"
            strprint = strprint & mArray(i, j)
            COL = COL + 1
NEXT_LOOP2:
         Next j
         Call mvsp.AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), mColumnAdj)

      Next i
      flagLastRec = True

      .EndDoc
      .TableBorder = tbNone

   End With

Call PrintOverlayPageNo(mvsp, , 0)
BEFORE_EXIT:
   Operate = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function



Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

Dim pcol() As Long


      If flagLastRec = True Then mvsp.CancelPrintFile = False

      If flagLastRec = True Then
         mvsp.CancelPrintFile = False
      Else
         mvsp.CancelPrintFile = True
      End If
      
      Call PrintFooterGlobal(mvsp, SCREEN_ID)

      mvsp.CancelPrintFile = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strSortItem As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim pcol() As Long
   Dim strprint As String
   With mvsp
   
'      TextAlign = .TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
   
      If Not mblnNewPage Then Exit Sub
      

      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
      
      
      ' ======= Default Report Head  ================
      mOverlayY = .currentY
      
      Call modUtil.PrintHeaderGlobal(mvsp, TITLE_NAME, "", "", , True)
      
      
      Call print_condition
      
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
  
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If .CancelPrintFile Then .CancelPrintFile = False
         End If
      End If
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
Dim sTableHead As String

Dim sTmp As String

   If Not mblnPrintHeader Then Exit Sub

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   mvsp.FontName = G_SRH_FONTNAMEHEADER
   mvsp.FontSize = G_SRH_FONTSIZEHEADER
   mvsp.FontBold = G_SRH_FONTBOLDHEADER
   
   
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, STR_HEADER, pcol(), mColumnAdj)
   
   mvsp.TableBorder = tbdTemp
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub
Private Sub print_condition()
On Error GoTo ErrHandle
   Dim tblBorder As TableBorderSettings
   Dim pcol() As Long
   
   tblBorder = mvsp.TableBorder
   mvsp.TableBorder = tbNone
   
   If mCondition = "" Then GoTo BEFORE_EXIT
   If Right$(mCondition, 1) <> ";" Then mCondition = mCondition & "|;"
   
   Call mvsp.AddTable_MAdj("<100|;", mCondition, pcol(), "0.97")
   
   mvsp.TableBorder = tblBorder
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub

