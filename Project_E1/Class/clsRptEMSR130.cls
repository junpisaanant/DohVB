VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR130"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport

Private Const MODULE_NAME = "clsRptEMSR130"
Private Const SCREEN_ID = "EMSR130"
Private Const TITLE_NAME = "รายงานการ Lock เครื่องจักรกล"

Private Const C_ORIENTATION = orLandscape
Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"
Private Const COLUMN_FORMAT  As String = "^4|^7|^6|^5|^21|^21|^8|^6|^5|^7;"
Private Const COLUMN_FORMAT1  As String = "^4|^7|^6|^5|^7|^7|^7|^7|^7|^7|^8|^6|^5|^7;"
Private Const COLUMN_ORG_ID  As String = "<4|96;"
Private Const DETAIL_FORMAT  As String = "^4|^7|^6|^5|<7|<7|<7|<7|<7|<7|<8|^6|<5|^7;"

Private Const CONST_COL_COUNT = 13
Private Const CONST_DOH_NO = 0
Private Const CONST_ORG_FULLCODE = 1
Private Const CONST_LICENSE_NUM = 2
Private Const CONST_EQ_MAKE_NAME = 3
Private Const CONST_EQ_MODEL_NAME = 4
Private Const CONST_CHASSIS_NUM = 5
Private Const CONST_EN_MAKE_NAME = 6
Private Const CONST_EN_MODEL = 7
Private Const CONST_ENGINE_NUM = 8
Private Const CONST_DOC_NO = 9
Private Const CONST_DOC_DATE = 10
Private Const CONST_LOCK_REASON_NAME = 11
Private Const CONST_EQ_STATUS_NAME = 12

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mExcel As Object
Private mParam As New Collection

Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean

Private mArray As CgrdArray
Private m_PWidth As Long
Private m_LWidth As Long
Private RowCount As Long
Private flaglastrec As Boolean

Private TITLE_NAME2 As String
Private TITLE_NAME3 As String

Private mskOrgid_from As String
Private txtOrgName_From As String
Private mskOrgid_To As String
Private txtOrgName_To As String
Private StartDate As String
Private EndDate As String
Private BudgetYear As String
Private LockReason As String

Private mOverlayY As Double

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings
Dim pCol() As Long
   
   With mVSP
   
      strFontName = .FontName
      intFSize = .FontSize
      blnFBold = .FontBold
      blnFUnderLine = .FontUnderline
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
   
      ' ROW 1
      .FontName = G_FONTNAMETOP
         
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME & "|" & ";", pCol(), , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
      .StartTable
      TITLE_NAME2 = "ปีงบประมาณ" & " " & mParam("BUDGET_YEAR")
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME2 & "|" & GetReportDateTime & ";", pCol(), , , , , False, True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
      If mParam("FROM_DOC_DATE") <> "" And mParam("TO_DOC_DATE") <> "" Then
         .StartTable
         TITLE_NAME3 = "วันที่" & " " & ThaiDate(mParam("FROM_DOC_DATE")) & " ถึง " & ThaiDate(mParam("TO_DOC_DATE"))
         Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME3 & "|" & "" & ";", pCol(), , , , , False, True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(16, tcFontSize, 1, 2)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
         .EndTable
      ElseIf mParam("FROM_DOC_DATE") <> "" Then
         .StartTable
         TITLE_NAME3 = "วันที่" & " " & mParam("FROM_DOC_DATE") & " " & "ถึง" & " " & mParam("FROM_DOC_DATE")
         Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME3 & "|" & "" & ";", pCol(), , , , , False, True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(16, tcFontSize, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 3)
         .EndTable
   
      End If
   
      Call print_condition
      Call PrintHeader
   
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If .CancelPrintFile Then .CancelPrintFile = False
         End If
      End If
   
      .FontName = strFontName
      .FontSize = intFSize
      .FontBold = blnFBold
      .FontUnderline = blnFUnderLine
      .TableBorder = tblBorder
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings

Dim sFormats(5) As String
Dim sTableHead As String
Dim lpos() As Long
Dim pCol() As Long
Dim dblLastY As Double
Dim y2 As Double

Dim i As Long
   
   If Not mblnPrintHeader Then Exit Sub
   
   With mVSP
      strFontName = .FontName
      intFSize = .FontSize
      blnFBold = .FontBold
      blnFUnderLine = .FontUnderline
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMEHEADER
      .FontSize = 12 'G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      
      dblLastY = .currentY
      
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, 10)
      
      sFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos())
      sTableHead = "ลำดับ|หมายเลข|รหัสศูนย์|เลข|เครื่องจักร|เครื่องยนต์|เลขที่หนังสือ|ลงวันที่|สาเหตุ|สถานะ;"
      Call .AddTable(sFormats(1), "", sTableHead, pCol(), , , , , False)
      y2 = .currentY
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 5, 6)
      sFormats(2) = VSP_CalTable(COLUMN_FORMAT1, m_LWidth, lpos())
      sTableHead = "ที่|เครื่องจักรกล|เครื่องจักรกล|ทะเบียน|ยี่ห้อ|รุ่น|เลขตัวรถ|ยี่ห้อ|รุ่น|เลขเครื่องยนต์|อนุมัติ|||ปัจจุบัน;"
      Call .AddTable(sFormats(2), "", sTableHead, pCol(), , , , , False)
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, 10)
      For i = 1 To 10
         Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT, i, .currentY, dblLastY)
      Next i
      Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, dblLastY)
      
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 6, mVSP.currentY, y2)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 7, mVSP.currentY, y2)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 9, mVSP.currentY, y2)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 10, mVSP.currentY, y2)
      
      .FontName = strFontName
      .FontSize = intFSize
      .FontBold = blnFBold
      .FontUnderline = blnFUnderLine
      .TableBorder = tblBorder
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub print_condition()
On Error GoTo ErrHandle
Dim strprintcon As String
Dim pCol() As Long
Dim strFormat As String

   strFormat = "<100|;"
   strprintcon = "เงื่อนไข : "

'   If mParam("BUDGET_YEAR") <> "" Then
'      BudgetYear = mParam("BUDGET_YEAR")
'      strprintcon = strprintcon & " ปีงบประมาณ " & BudgetYear & " ,"
'   End If

   If mParam("LOCK_REASON_NAME") <> "" Then
      LockReason = mParam("LOCK_REASON_NAME")
      strprintcon = strprintcon & " สาเหตุการ Lock เครื่องจักรกล " & LockReason & " ,"
   End If

   If mParam("FROM_ORG_CODE") <> "" And mParam("TO_ORG_CODE") <> "" And mParam("TO_ORG_CODE") <> mParam("FROM_ORG_CODE") Then
      mskOrgid_from = mParam("FROM_ORG_CODE")
      txtOrgName_From = mParam("FROM_ORG_NAME")
      mskOrgid_To = mParam("TO_ORG_CODE")
      txtOrgName_To = mParam("TO_ORG_NAME")
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลต้นสังกัด " & mskOrgid_from & " " & txtOrgName_From
      strprintcon = strprintcon & " ถึง "
      strprintcon = strprintcon & mskOrgid_To & ": " & txtOrgName_To & " ,"
   ElseIf mParam("FROM_ORG_CODE") <> "" And mParam("TO_ORG_CODE") <> "" Then
      mskOrgid_from = mParam("FROM_ORG_CODE")
      txtOrgName_From = mParam("FROM_ORG_NAME")
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลต้นสังกัด " & mskOrgid_from & " " & txtOrgName_From & " ,"
   End If

   If mParam("FROM_DOC_DATE") <> "" And mParam("TO_DOC_DATE") <> "" And mParam("FROM_DOC_DATE") <> mParam("TO_DOC_DATE") Then
      StartDate = ThaiDate(mParam("FROM_DOC_DATE"))
      EndDate = ThaiDate(mParam("TO_DOC_DATE"))
      strprintcon = strprintcon & " วันที่ตรวจรับ " & StartDate
      strprintcon = strprintcon & " ถึง " & EndDate & ","
   ElseIf mParam("FROM_DOC_DATE") <> "" And mParam("TO_DOC_DATE") = "" Then
      StartDate = ThaiDate(mParam("FROM_DOC_DATE"))
      strprintcon = strprintcon & " วันที่ตรวจรับ : " & StartDate & ","
   End If

   If Right$(strprintcon, 1) = "," Then strprintcon = Left$(strprintcon, Len(strprintcon) - 1)
   strprintcon = strprintcon & "|"
   Call mVSP.AddTable(strFormat, "", strprintcon, pCol())

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub

Private Function Operate(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long
Dim Row_id As Long
   Operate = False

   If Not GetData(Errcode) Then GoTo BEFORE_EXIT
   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT

      m_PWidth = .PageWidth
      m_LWidth = m_PWidth - .MarginLeft - .MarginRight

      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL

      flaglastrec = False
      .StartDoc

      For i = 1 To RowCount
         Row_id = Row_id + 1

         .TableBorder = tbAll
         strprint = Format(i, "#,##0") & "|" & _
            mArray(i, CONST_DOH_NO) & "|" & _
            mArray(i, CONST_ORG_FULLCODE) & "|" & _
            mArray(i, CONST_LICENSE_NUM) & "|" & _
            mArray(i, CONST_EQ_MAKE_NAME) & "|" & _
            mArray(i, CONST_EQ_MODEL_NAME) & "|" & _
            mArray(i, CONST_CHASSIS_NUM) & "|" & _
            mArray(i, CONST_EN_MAKE_NAME) & "|" & _
            mArray(i, CONST_EN_MODEL) & "|" & _
            mArray(i, CONST_ENGINE_NUM) & "|" & _
            mArray(i, CONST_DOC_NO) & "|" & _
            mArray(i, CONST_DOC_DATE) & "|" & _
            mArray(i, CONST_LOCK_REASON_NAME) & "|" & _
            mArray(i, CONST_EQ_STATUS_NAME) & ";"
            
         Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pCol(), "")

         .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
      Next i

      flaglastrec = True
      .EndDoc

   End With

   
   Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)

   Operate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Function

Private Function GetData(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim strSOption As String
   Dim pSASD As Long
   Dim sData As String
   Dim lngRowCount As Long, lngColCount As Long
   Dim pData() As String, pDataReturn() As String
   Dim rcode As Long
   Dim i As Long
   
   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   
   If mParam("LOCK_REASON_CODE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "LOCK_REASON_CODE", mParam("LOCK_REASON_CODE")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "LOCK_REASON_CODE", "") Then GoTo BEFORE_EXIT
   End If
   
   If mParam("FROM_DOC_DATE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_DOC_DATE", mParam("FROM_DOC_DATE")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "FROM_DOC_DATE", "") Then GoTo BEFORE_EXIT
   End If
   If mParam("TO_DOC_DATE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_DOC_DATE", mParam("TO_DOC_DATE")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "TO_DOC_DATE", "") Then GoTo BEFORE_EXIT
   End If
   
   If mParam("FROM_ORG_CODE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", Replace$(mParam("FROM_ORG_CODE"), "-", "")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", "") Then GoTo BEFORE_EXIT
   End If
   If mParam("TO_ORG_CODE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", Replace$(mParam("TO_ORG_CODE"), "-", "")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", "") Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "E1_RepEMSR130", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, Errcode) Then
      If Errcode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If

   lngRowCount = val(SASDGetValue(gSaSc, rcode, "ROWS"))
   lngColCount = val(SASDGetValue(gSaSc, rcode, "COLUMNS"))
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String

   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)
   
   Set mArray = New CgrdArray
   Call mArray.init(CONST_COL_COUNT)
   Call mArray.Clear

   For i = 0 To RowCount - 1
      Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)

      pData(CONST_DOH_NO) = Format_Machine(pDataReturn(CONST_DOH_NO))
      pData(CONST_ORG_FULLCODE) = Format_Org(pDataReturn(CONST_ORG_FULLCODE))
      pData(CONST_LICENSE_NUM) = pDataReturn(CONST_LICENSE_NUM)
      pData(CONST_EQ_MAKE_NAME) = pDataReturn(CONST_EQ_MAKE_NAME)
      pData(CONST_EQ_MODEL_NAME) = pDataReturn(CONST_EQ_MODEL_NAME)
      pData(CONST_CHASSIS_NUM) = pDataReturn(CONST_CHASSIS_NUM)
      pData(CONST_EN_MAKE_NAME) = pDataReturn(CONST_EN_MAKE_NAME)
      pData(CONST_EN_MODEL) = pDataReturn(CONST_EN_MODEL)
      pData(CONST_ENGINE_NUM) = pDataReturn(CONST_ENGINE_NUM)
      pData(CONST_DOC_NO) = pDataReturn(CONST_DOC_NO)
      pData(CONST_DOC_DATE) = ThaiDate(pDataReturn(CONST_DOC_DATE), False)
      pData(CONST_LOCK_REASON_NAME) = pDataReturn(CONST_LOCK_REASON_NAME)
      pData(CONST_EQ_STATUS_NAME) = pDataReturn(CONST_EQ_STATUS_NAME)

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
      GoTo BEFORE_EXIT
   End If
   Previews = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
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

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings

Dim yy As Long
Dim XX As Long

   With mVSP
      strFontName = .FontName
      intFSize = .FontSize
      blnFBold = .FontBold
      blnFUnderLine = .FontUnderline
      tblBorder = .TableBorder
      
      .FontName = G_FONTNAMEBOTTOM
      .FontSize = 12 'G_FONTSIZEBOTTOM
      .FontBold = G_FONTBOLDBOTTOM

      yy = .currentY
      XX = .currentX
      .currentX = .MarginLeft
      .currentY = .PageHeight - .MarginBottom + 50
      .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
      .TextAlign = taLeftMiddle
      .Text = "รหัสรายงาน : " & SCREEN_ID
      .TextAlign = taCenterMiddle
      .Text = "กรมทางหลวง"
      .TextAlign = taRightMiddle
      .Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
      .currentX = XX
      .currentY = yy
      
      .FontName = strFontName
      .FontSize = intFSize
      .FontBold = blnFBold
      .FontUnderline = blnFUnderLine
      .TableBorder = tblBorder
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub
