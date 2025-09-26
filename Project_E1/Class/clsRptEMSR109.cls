VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR109"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR109"
Private Const SCREEN_ID = "EMSR109"
Private Const TITLE_NAME = "บัญชีทะเบียนรถตาม"
Private Const TITLE_NAME2 = "จดทะเบียนเดือน"
Private Const C_ORIENTATION = orPortrait
Private Const C_HEAD_FILE_FORMAT As String = "<15|^70|>15;"
Private Const C_HEAD_FILE_FORMAT1 As String = "<15|^60|>25;"
Private Const DETAIL_FORMAT = "^8|^17|^8|^17|^8|^17|^8|^17;"
Private Const COLUMN_FORMAT = "^8|^17|^8|^17|^8|^17|^8|^17;"
Private Const SUMTOTAL_FORMAT As String = "<27|>8|>9|>9|>10|>7|>10|>8|>11;"


Private Const CONST_COL_COUNT = 2
Private Const CONST_NO = 0
Private Const CONST_LICENSE_NUM = 1


Private mArrayRegType As CgrdArray
Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mSumTotal() As Double
Private OldDoh_no As String
Private OldLicense_Num As String
Dim FlagLastrow As Boolean
Dim mStartYHeader As Double
Dim mLastYofPage As Double
Dim flaglastrec As Boolean
Private mConditionName As String
Private mOverlayY As Double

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
   Set mArrayRegType = RHS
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

Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(ErrCode As Long) As Boolean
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

Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   If Not Operate(ErrCode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
   
      Previews = True
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(ErrCode)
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
   Dim strMonth As String
   Dim strRecord As String
   Dim strSortItem As String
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

      mOverlayY = .currentY
      If mParam("SERVICE_OPTION") = "1" Then
         strSortItem = "ไม่ระบุอายุการใช้งาน"
      ElseIf mParam("SERVICE_OPTION") = "2" Then
         strSortItem = "อายุการใช้งานไม่เกิน" & Space$(1) & mParam("ECO_LIFE_MOF") & " ปี"
      ElseIf mParam("SERVICE_OPTION") = "3" Then
         strSortItem = "อายุการใช้งานเกิน" & Space$(1) & mParam("ECO_LIFE_MOF") & " ปี"
      End If
      strRecord = frmEMSS126.txtrecordDesc(1).Text
      strMonth = frmEMSS126.cboTax_Date(1).Text
      
      
      strDate = GetServerUserDate(True)
      
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP

      Call PrintHeaderGlobal(mVSP, "บัญชีรถ" & strSortItem & " สิ้นอายุภาษีเดือน " & strMonth, "", "")

      .FontSize = 16
      Call .AddTable("<100|;", "", mConditionName & "|;", pCol)
            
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
   mVSP.FontSize = 16
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   
   
   mVSP.TableBorder = tbAll
   sTableHead = "ลำดับที่|เลขทะเบียน|ลำดับที่|เลขทะเบียน|ลำดับที่|เลขทะเบียน|ลำดับที่|เลขทะเบียน;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetData(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim Rowcount As Long
Dim lngRowCount As Long, lngColCount As Long
Dim pData() As String, pDataReturn() As String
Dim i As Long
Dim selectedCount As Long
Dim strprint As String
Dim pCol() As Long
   GetData = False
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mParam("SERVICE_OPTION")) Then GoTo BEFORE_EXIT
   If mParam("TAX_MONTH") <> "" Then      ' งวดภาษี
      If Not SASDAddVar(gSaSc, pSASD, "TAX_MONTH", mParam("TAX_MONTH")) Then GoTo BEFORE_EXIT
   End If
   If mParam("REG_TYPE_ID") <> "" Then   ' รหัสอ้างอิงทะเบียน
      If Not SASDAddVar(gSaSc, pSASD, "REG_TYPE_ID", mParam("REG_TYPE_ID")) Then GoTo BEFORE_EXIT
   End If
   If mParam("ECO_LIFE_MOF") <> "" Then  ' อายุการใช้งาน
      If Not SASDAddVar(gSaSc, pSASD, "ECO_LIFE_MOF", mParam("ECO_LIFE_MOF")) Then GoTo BEFORE_EXIT
   End If
   
   mConditionName = ""
   selectedCount = 0
   Dim tmp As String
   For i = 1 To mArrayRegType.ItemCount
      If mArrayRegType(i, 0) <> "0" And mArrayRegType(i, 0) <> "False" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "REG_TYPE_ID", mArrayRegType(i, 3), selectedCount) Then GoTo BEFORE_EXIT
         selectedCount = selectedCount + 1
         
         tmp = mArrayRegType(i, 1) & " " & mArrayRegType(i, 2)
         If mConditionName <> "" Then mConditionName = mConditionName & " , "
         mConditionName = mConditionName & tmp
      End If
   Next i
   
   If mConditionName <> "" Then
      mConditionName = "เงื่อนไขรหัสจดทะเบียน : " & mConditionName
   End If
   
'   If mParam("SERVICE_OPTION") <> "" Then
'      If mParam("SERVICE_OPTION") = "1" Then
'         mConditionName = mConditionName & " , อายุการใช้งาน : ไม่ระบุ "
'      ElseIf mParam("SERVICE_OPTION") = "1" Then
'         mConditionName = mConditionName & " , อายุการใช้งาน : อายุไม่เกิน " & mParam("ECO_LIFE_MOF") & " ปี"
'      ElseIf mParam("SERVICE_OPTION") = "1" Then
'         mConditionName = mConditionName & " , อายุการใช้งาน : อายุเกิน " & mParam("ECO_LIFE_MOF") & " ปี"
'      End If
'
'   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "REG_TYPE_COUNT", selectedCount) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_RepEMSR109", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSaSc, rcode, ErrCode) Then
      If ErrCode <> RET_DATA_NOT_FOUND Then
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
   mArray.Clear
   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   
   Set mArray = New CgrdArray
   mArray.init (CONST_COL_COUNT)
   mArray.Clear
   For i = 0 To Rowcount - 1
      
      Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
      pData(CONST_NO) = i + 1
      pData(CONST_LICENSE_NUM) = pDataReturn(CONST_LICENSE_NUM - 1) '0
      
      mArray.Add pData()
      strprint = strprint & "|" & pData(CONST_NO) & "|" & pData(CONST_LICENSE_NUM)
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


Private Function Operate(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long

Dim lngCurIndex As Long
Dim lngTemp As Long
Dim a() As String
Dim lngMax As Long
Dim ColperPage As Long
Dim allPage As Long
Dim n As Long
   Operate = False
   
   If Not GetData(ErrCode) Then GoTo BEFORE_EXIT
   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      flaglastrec = False
      .StartDoc
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 14
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      lngTemp = 0
      lngMax = mArray.ItemCount
      ColperPage = 128
      
      allPage = lngMax \ ColperPage
      If lngMax Mod ColperPage > 0 Then
         allPage = allPage + 1
      End If
         
      lngTemp = 0
      For n = 1 To allPage
      
         For i = 1 To 32
            If ((i + lngTemp) <= lngMax) Then
               strprint = (mArray((i + lngTemp), CONST_NO)) & "|" & mArray((i + lngTemp), CONST_LICENSE_NUM)
            Else
               strprint = "|"
            End If
            
            If (((i + lngTemp) + 32) <= lngMax) Then
               strprint = strprint & "|" & (mArray((i + lngTemp), CONST_NO) + 32) & "|" & mArray(((i + lngTemp) + 32), CONST_LICENSE_NUM)
            Else
               strprint = strprint & "||"
            End If
               
            If (((i + lngTemp) + 64) <= lngMax) Then
               strprint = strprint & "|" & (mArray((i + lngTemp), CONST_NO) + 64) & "|" & mArray(((i + lngTemp) + 64), CONST_LICENSE_NUM)
            Else
               strprint = strprint & "||"
            End If
            
            If (((i + lngTemp) + 96) <= lngMax) Then
               strprint = strprint & "|" & (mArray((i + lngTemp), CONST_NO) + 96) & "|" & mArray(((i + lngTemp) + 96), CONST_LICENSE_NUM)
            Else
               strprint = strprint & "||"
            End If
            
            Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
         Next i
         
         lngTemp = lngTemp + ColperPage
         If n < allPage Then
            .NewPage
         End If
         
      Next n

      flaglastrec = True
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
Dim saveFontName As String
Dim saveFontSize As Integer
Dim saveFontBold As Boolean
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String

   saveFontName = mVSP.FontName
   saveFontSize = mVSP.FontSize
   saveFontBold = mVSP.FontBold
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
   mVSP.FontName = saveFontName
   mVSP.FontSize = saveFontSize
   mVSP.FontBold = saveFontBold

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub







