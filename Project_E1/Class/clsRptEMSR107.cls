VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR107"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR107"
Private Const SCREEN_ID = "EMSR107"
Private Const TITLE_NAME = "ส่วนบริหารเครื่องจักรกล สำนักเครื่องกลและสื่อสาร"
Private Const TITLE_NAME2 = "บัญชีรถตาม พ.ร.บ. รถยนต์"
Private Const C_ORIENTATION = orPortrait


Private Const C_HEAD_FILE_FORMAT As String = "<20|^60|>20;"
Private Const C_HEAD_FILE_FORMAT_2 As String = "<30|^40|>30;"

Private Const COLUMN_FORMAT  As String = "^7|^23|^23|^13|^16;"
Private Const DETAIL_FORMAT  As String = "^7|<23|<23|<13|^16;"

Private Const CONST_COL_COUNT = 5
Private Const CONST_NO = 0
Private Const CONST_CHASSIS_NUM = 1
Private Const CONST_ENGINE_CUR_NUM = 2
Private Const CONST_LICENSE_NUM = 3
Private Const CONST_DOH_NO = 4

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Dim flaglastrec As Boolean

Private mOverlayY As Double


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
   Set mArray = Nothing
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
'Set mcgrdArray = RHS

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
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   If Not Operate(Errcode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

      If mVSP.SaveFile Then
        If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
      
      If flaglastrec = True Then mVSP.CancelPrintFile = False
      
      Call PrintFooter
      
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If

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
   Dim strDate As String
   Dim pCol() As Long
   
   With mVSP
      
      'TextAlign = mVSP.TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If

      
      If frmEMSS126.cboSort.listindex = 0 Then
         mFlagSortItem = True   ' sort by car
      Else
         mFlagSortItem = False  ' sort by engin
      End If
      strSortItem = frmEMSS126.cboSort.List(frmEMSS126.cboSort.listindex)
   
      .TableBorder = tbNone
      
      mOverlayY = .currentY
      
       
      .FontName = G_FONTNAMETOP
      strDate = GetServerUserDate(True)
      
      Call PrintHeaderGlobal(mVSP, TITLE_NAME, TITLE_NAME2 & Space$(1) & strSortItem, "", , , "<10|^80|>10;")

'      .StartTable
'      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME & "|" & ";", pCol, , , , , , True)
'      Call .TableCell(True, tcFontBold, 1, 2)
'      Call .TableCell(16, tcFontSize, 1, 2)
'      Call .TableCell(14, tcFontSize, 1, 3)
'      .EndTable
'      .StartTable
'      Call .AddTable(C_HEAD_FILE_FORMAT_2, "", "|" & TITLE_NAME2 & Space$(1) & strSortItem & "|" & "วันที่พิมพ์ : " & strDate & ";", pCol, , , , , False, True)
'      Call .TableCell(True, tcFontBold, 1, 2)
'      Call .TableCell(16, tcFontSize, 1, 2)
'      Call .TableCell(14, tcFontSize, 1, 3)
'      .EndTable

      
      Call PrintHeader
      
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If .CancelPrintFile Then .CancelPrintFile = False
         End If
      End If

'   mVSP.TextAlign = TextAlign
   
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String

   If Not mblnPrintHeader Then Exit Sub
   
   
   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   If mFlagSortItem = True Then
      sTableHead = "ลำดับที่|หมายเลขตัวรถ|หมายเลขเครื่องยนต์|หมายเลขทะเบียน|หมายเลขรหัสกรม;"
      Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   Else
      sTableHead = "ลำดับที่|หมายเลขเครื่องยนต์|หมายเลขตัวรถ|หมายเลขทะเบียน|หมายเลขรหัสกรม;"
      Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   End If
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RowCount As Long
Dim lngRowCount As Long, lngColCount As Long
Dim pData() As String, pDataReturn() As String
Dim i As Long
Dim strprint As String
Dim pCol() As Long
   GetData = False
   
   'mArray.Clear
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If mParam("SERVICE_OPTION") <> "" Then
      If mParam("SERVICE_OPTION") = "A" Then
         If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "A") Then GoTo BEFORE_EXIT   'sort  car No.
      ElseIf mParam("SERVICE_OPTION") = "B" Then
         If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "B") Then GoTo BEFORE_EXIT   'sort  Motor No.
      End If
   End If
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_RepEMSR107", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_RepEMSR107" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_RepEMSR107", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   
   If Not SASDShow_Return_Get(gSaSc, rcode, Errcode) Then
      If Errcode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If

   
   lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   lngColCount = val(SASDGetValue(gSaSc, rcode, COL_COUNT))
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   RowCount = val(sData)
   mArray.Clear
   mArray.init (CONST_COL_COUNT)

      For i = 0 To RowCount - 1
         
         Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
         pData(CONST_NO) = i + 1
         
         pData(CONST_DOH_NO) = Format_DohId(pDataReturn(CONST_DOH_NO)) '4
         pData(CONST_CHASSIS_NUM) = pDataReturn(CONST_CHASSIS_NUM) '1
         pData(CONST_ENGINE_CUR_NUM) = pDataReturn(CONST_ENGINE_CUR_NUM) '2
         pData(CONST_LICENSE_NUM) = pDataReturn(CONST_LICENSE_NUM) '3
         mArray.Add pData()
         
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


Private Function Operate(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long
      Operate = False
      
      If Not GetData(Errcode) Then Exit Function
      
      
      With mVSP
      .MarginTop = G_MARGINTOP
         .Orientation = C_ORIENTATION
         .MarginBottom = G_MARGINBOTTOM
         .MarginLeft = G_MARGINLEFT
         .MarginRight = G_MARGINRIGHT
         
         .StartDoc
         
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         flaglastrec = False

         For i = 1 To mArray.ItemCount
         
            strprint = Format(mArray(i, CONST_NO), "#,##0") & "|"
            
            If mFlagSortItem = True Then
               strprint = strprint & mArray(i, CONST_CHASSIS_NUM) & "|"
               strprint = strprint & mArray(i, CONST_ENGINE_CUR_NUM) & "|"
            Else
               strprint = strprint & mArray(i, CONST_ENGINE_CUR_NUM) & "|"
               strprint = strprint & mArray(i, CONST_CHASSIS_NUM) & "|"
            End If
               strprint = strprint & mArray(i, CONST_LICENSE_NUM) & "|"
               strprint = strprint & mArray(i, CONST_DOH_NO) & ";"
               
               Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
   
         Next i
         
         flaglastrec = True
         .TableBorder = tbNone
         .EndDoc
   
      End With
   
      Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)
   
      Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg

End Function


Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String
Dim strfontsize As Long

   strfontsize = mVSP.FontSize
   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.FontSize = G_FONTSIZEBOTTOM
   mVSP.FontBold = G_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.currentX = XX
   mVSP.currentY = yy
   mVSP.FontSize = strfontsize
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub


