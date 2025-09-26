VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR137"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR137"
Private Const SCREEN_ID = "EMSR137"
Private Const TITLE_NAME = "ส่วนบริหารเครื่องจักรกล สำนักเครื่องกลและสื่อสาร"
Private Const TITLE_NAME2 = "รายงานหมายเลขเครื่องยนต์ไม่ตรงกับที่จดทะเบียนครั้งแรก"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<15|^65|>20;"


Private Const COLUMN_FORMAT1  As String = "^4|^8|^8|^12|^10|^12|^12|^12|^23;"
Private Const COLUMN_ORG_ID  As String = "<4|96;"
Private Const DETAIL_FORMAT  As String = "^4|^8|^8|^12|<10|<12|<12|<12|<23;"

Private Const CONST_COL_COUNT = 10
Private Const CONST_NO = 0
Private Const CONST_LICENSE_NUM = 1
Private Const CONST_LICENSE_DATE = 2
Private Const CONST_EQ_DOH_NO = 3
Private Const CONST_EQ_MAKE_NAME = 4
Private Const CONST_CHASSIS_NUM = 5
Private Const CONST_ENGINE_NUM = 6
Private Const CONST_ENGINE_CUR_NUM = 7
Private Const CONST_Org_FullCode = 8
Private Const CONST_ORG_NAME = 9
Private mRepCondition As String
Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean

Private m_PWidth As Long
Private m_LWidth As Long
Private m_strHdrTables(5) As String
Private m_strFormats(5) As String
Private OldOrg_ID As String
Private OldOrg_NAME As String
Dim Rowcount As Long
Dim rcode As Long
Dim pData() As String
Dim strprint As String
Dim pDataReturn() As String
Dim mStartYHeader As Double
Dim mLastYofPage As Double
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
   'Prints = Operate(False, ErrCode)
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
      
      
      ' ======= Default Report Head  ================
      mOverlayY = .currentY
      
      .TableBorder = tbNone
      .FontName = G_FONTNAMEDETAIL
      strDate = Left$(GetServerUserDate(True), 16)

      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME & "|" & ";", pCol(), , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME2 & gStrReport114_115 & "|" & GetReportDateTime & ";", pCol(), , , , , False, True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
      
      .FontSize = 12
      .TableBorder = tbNone
      Call .AddTable_MAdj("100|;", mRepCondition & "|;", pCol, "")
      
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
Dim dblLastY As Double
Dim lpos() As Long
Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim m_Y2 As Double
Dim a As Long
   If Not mblnPrintHeader Then Exit Sub
      mVSP.FontName = G_FONTNAMEHEADER
      mVSP.FontSize = 12 'G_FONTSIZEHEADER
      mVSP.FontBold = G_FONTBOLDHEADER
      tbdTemp = mVSP.TableBorder
      dblLastY = mVSP.currentY
      
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT1, 1, 9)
      
      m_strFormats(1) = VSP_CalTable(COLUMN_FORMAT1, m_LWidth, lpos())
      sTableHead = "ลำดับ|เลขทะเบียน|วันจดทะเบียน|หมายเลขรหัสกรม|ยี่ห้อเครื่องจักร|เลขตัวถัง|เลขเครื่องยนต์|เลขเครื่องยนต์|ศูนย์เครื่องจักรกลต้นสังกัด;"
      Call mVSP.AddTable(COLUMN_FORMAT1, "", sTableHead, pCol(), , , , , False)


      sTableHead = "ที่||||||จดทะเบียน|ปัจจุบัน|;"
      Call mVSP.AddTable(COLUMN_FORMAT1, "", sTableHead, pCol(), , , , , False)
      
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT1, 1, 9)
      For a = 1 To 9
         Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, a, mVSP.currentY, dblLastY)
      Next a
      
      Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, dblLastY)
      
'      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 8, mVSP.currentY, m_Y2)
'      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 9, mVSP.currentY, m_Y2)
   
   mVSP.TableBorder = tbNone
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetData(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim strSOption As String
Dim pSASD As Long
Dim sData As String
Dim lngRowCount As Long, lngColCount As Long
Dim pData() As String, pDataReturn() As String
Dim i As Long
   GetData = False
   
   mRepCondition = ""
   
   If mParam("EQ_TYPE_CODE_FR") <> "" Then
      mRepCondition = mRepCondition & "รหัสเครื่องจักรกล " & mParam("EQ_TYPE_CODE_FR")
      If mParam("EQ_TYPE_CODE_TO") <> "" And mParam("EQ_TYPE_CODE_FR") <> mParam("EQ_TYPE_CODE_TO") Then
         mRepCondition = mRepCondition & " ถึง " & mParam("EQ_TYPE_CODE_TO")
      End If
   End If
   
   'If mRepCondition <> "" Then
   mRepCondition = "เงื่อนไข : " & mRepCondition
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", Trim(mParam("BUDGET_EQUIP_TYPE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FR", Trim(mParam("EQ_TYPE_CODE_FR"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", Trim(mParam("EQ_TYPE_CODE_TO"))) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_RepEMSR137", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
    
   If Not SASDShow_Return_Get(gSaSc, rcode, ErrCode) Then
      If ErrCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   lngRowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   lngColCount = val(SASDGetValue(gSaSc, rcode, COL_COUNT))
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   sData = gSaSc.SASDGetValue(rcode, row_count)
   Rowcount = val(sData)
   Set mArray = New CgrdArray
   mArray.init (CONST_COL_COUNT)
   mArray.Clear
      
      For i = 0 To Rowcount - 1
         
         Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
         pData(CONST_NO) = val(pData(CONST_NO)) + 1
         pData(CONST_LICENSE_NUM) = pDataReturn(CONST_LICENSE_NUM)   'CONST_License_Num
         pData(CONST_LICENSE_DATE) = ThaiDate(pDataReturn(CONST_LICENSE_DATE), False)   'CONST_LICENSE_DATE
         pData(CONST_EQ_DOH_NO) = Format_DohId(pDataReturn(CONST_EQ_DOH_NO)) 'CONST_EQ_DOH_NO
         pData(CONST_EQ_MAKE_NAME) = pDataReturn(CONST_EQ_MAKE_NAME)   'CONST_EQ_MAKE_NAME
         pData(CONST_CHASSIS_NUM) = pDataReturn(CONST_CHASSIS_NUM)    'CONST_CHASSIS_NUM
         pData(CONST_ENGINE_NUM) = pDataReturn(CONST_ENGINE_NUM)   'CONST_ENGINE_NUM
         pData(CONST_ENGINE_CUR_NUM) = pDataReturn(CONST_ENGINE_CUR_NUM)      'CONST_ENGINE_CUR_NUM
         pData(CONST_Org_FullCode) = pDataReturn(CONST_Org_FullCode) 'CONST_Org_FullCode
         pData(CONST_ORG_NAME) = pDataReturn(CONST_ORG_NAME)
         
         If pData(CONST_Org_FullCode) <> "" Then
            pData(CONST_Org_FullCode) = Format_OrgAddress(pData(CONST_Org_FullCode))
         End If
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

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String
Dim strfontsize As String

   strfontsize = mVSP.FontSize
   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.FontSize = 12 'G_FONTSIZEBOTTOM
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


Private Function Operate(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long
Dim Row_id As Long
   Operate = False
      
      If Not GetData(ErrCode) Then GoTo BEFORE_EXIT
      With mVSP
         .Orientation = C_ORIENTATION
         .MarginTop = G_MARGINTOP
         .MarginBottom = G_MARGINBOTTOM
         .MarginLeft = G_MARGINLEFT
         .MarginRight = G_MARGINRIGHT
         m_PWidth = mVSP.PageWidth
         m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
'/////////////////////////////////StartDoc//////////////////////////////////////

         .StartDoc
   
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 12
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         flaglastrec = False
         For i = 1 To Rowcount
            Row_id = Row_id + 1
            strprint = Row_id & "|" & mArray(i, CONST_LICENSE_NUM) & "|" & _
                          mArray(i, CONST_LICENSE_DATE) & "|" & mArray(i, CONST_EQ_DOH_NO) & "|" & mArray(i, CONST_EQ_MAKE_NAME) & "|" & _
                          mArray(i, CONST_CHASSIS_NUM) & "|" & _
                          mArray(i, CONST_ENGINE_NUM) & "|" & _
                          mArray(i, CONST_ENGINE_CUR_NUM) & "|" & mArray(i, CONST_Org_FullCode) & " " & mArray(i, CONST_ORG_NAME) & ";"
             Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
             
            mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
            
            mLastYofPage = mVSP.currentY
   
         Next i
         flaglastrec = True
         .EndDoc
   '///////////////////////////////  EndDoc  ///////////////////////////////////
      End With
   
   Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)
   
   Operate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function





