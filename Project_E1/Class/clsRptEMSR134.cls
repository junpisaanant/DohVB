VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR134"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport

Private Const MODULE_NAME = "clsRptEMSR134"
Private Const SCREEN_ID = "EMSR134"
Private Const TITLE_NAME = "ส่วนบริหารเครื่องจักรกล สำนักเครื่องกลและสื่อสาร"
Private mConditionName As String
Private Const C_ORIENTATION = orLandscape
Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"
 Private Const COLUMN_FORMAT  As String = "^3|^0|^6|^9|^5|^6|^23|^21|^6;"
Private Const COLUMN_FORMAT1  As String = "^3|^0|^6|^9|^5|^6|^6|^9|^8|^6|^8|^7|^6;"
 Private Const DETAIL_FORMAT  As String = "^3|^0|^6|^9|^5|^6|<6|<9|<8|<6|<8|<7|<6;"
Private Const COLUMN_ORG_ID  As String = "<4|96;"
Private Const SUM_FORMAT  As String = ">10|^9|^5|<55;"

Private Enum COL
   CONST_ORG_FULLCODE = 0
   CONST_DOH_NO
   CONST_LICENSE_NUM
   CONST_REG_EXP_DATE
   CONST_EQ_MAKE_NAME
   CONST_EQ_MODEL_NAME
   CONST_CHASSIS_NUM
   CONST_EN_MAKE_NAME
   CONST_EN_MODEL
   CONST_ENGINE_CUR_NUM
   CONST_STATUS
   CONST_TAX_MONTH
   CONST_COST
   CONST_COL_COUNT
End Enum

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mExcel As Object
Private mParam As New Collection

Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean

Private strGroupHeader As String

Private mArrayRegType As CgrdArray
Private mArray As CgrdArray
Private m_PWidth As Long
Private m_LWidth As Long
Private RowCount As Long
Private flaglastrec As Boolean

Private TITLE_NAME2 As String

Private mskOrgid_from As String
Private txtOrgName_From As String
Private mskOrgid_To As String
Private txtOrgName_To As String

Private mOverlayY As Double

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings
Dim strDate As String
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
   
      strDate = GetReportDateTime
      
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME & "|" & ";", pCol(), , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
      .StartTable
      
      If mParam("TO_MONTH_NAME") <> "" Then
         TITLE_NAME2 = "บัญชีรถ แยกตามเดือนที่สิ้นอายุภาษี ตั้งแต่ เดือน " & mParam("FROM_MONTH_NAME") & " ถึง " & mParam("TO_MONTH_NAME")
      Else
         TITLE_NAME2 = "บัญชีรถ แยกตามเดือนที่สิ้นอายุภาษี ตั้งแต่ เดือน " & mParam("FROM_MONTH_NAME") & " ถึง " & mParam("FROM_MONTH_NAME")
      End If
      
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME2 & "|" & strDate & ";", pCol(), , , , , False, True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      
      .EndTable
      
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
      .FontSize = 16 'G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      
      mVSP.TableBorder = tbNone
      Call mVSP.AddTable("<100|;", "", mConditionName & "|;", pCol())

      
      
      
      sTableHead = "[" & strGroupHeader & "]|;"
      Call mVSP.AddTable("<100|;", "", sTableHead, pCol(), , , , , False)
      dblLastY = .currentY
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, 9)
      .FontSize = 13
      sFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos())
      sTableHead = "ลำดับ|เดือน|รหัสศูนย์|หมายเลข|เลข|วันสิ้น|เครื่องจักรกล|เครื่องยนต์|สถานะ;"
      Call .AddTable(sFormats(1), "", sTableHead, pCol(), , , , , False)
      y2 = .currentY
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 7, 8)
      sFormats(2) = VSP_CalTable(COLUMN_FORMAT1, m_LWidth, lpos())
      sTableHead = "ที่||เครื่องจักรกล|รหัสกรม|ทะเบียน|อายุภาษี|ยี่ห้อ|รุ่น|เลขตัวรถ|ยี่ห้อ|รุ่น|เลขเครื่องยนต์|เครื่องจักรกล;"
      Call .AddTable(sFormats(2), "", sTableHead, pCol(), , , , , False)
      Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, 9)
      For i = 1 To 9
         Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT, i, .currentY, dblLastY)
      Next i
      Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, dblLastY)
      
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 8, mVSP.currentY, y2)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 9, mVSP.currentY, y2)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 11, mVSP.currentY, y2)
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT1, 12, mVSP.currentY, y2)
      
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

Dim tmpFontBold As Boolean
Dim tmpFontSize As Integer
Dim tmpBorder As TableBorderSettings

   tmpFontBold = mVSP.FontBold
   tmpFontSize = mVSP.FontSize
   tmpBorder = mVSP.TableBorder
   
   strFormat = "<100|;"
   strprintcon = "เงื่อนไข : "
   mVSP.FontSize = 16
   If mParam("FROM_ORG_CODE") <> "" And mParam("TO_ORG_CODE") <> "" Then
      mskOrgid_from = mParam("FROM_ORG_CODE")
      txtOrgName_From = mParam("FROM_ORG_NAME")
      mskOrgid_To = mParam("TO_ORG_CODE")
      txtOrgName_To = mParam("TO_ORG_NAME")
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลต้นสังกัด " & mskOrgid_from & " : " & txtOrgName_From
      strprintcon = strprintcon & " ถึง " & mskOrgid_To & ": " & txtOrgName_To & ","
   ElseIf mParam("FROM_ORG_CODE") <> "" And mParam("TO_ORG_CODE") <> "" Then
      mskOrgid_from = mParam("FROM_ORG_CODE")
      txtOrgName_From = mParam("FROM_ORG_NAME")
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลต้นสังกัด " & mskOrgid_from & " : " & txtOrgName_From & ","
   End If
   
   Select Case mParam("SRH_OPTION")
      Case "1"
         strprintcon = strprintcon & " ไม่ระบุอายุการใช้งาน,"
      Case "2"
         strprintcon = strprintcon & " อายุการใช้งาน" & "ไม่เกิน " & mParam("ECO_LIFE_MOF") & " ปี,"
      Case "3"
         strprintcon = strprintcon & " อายุการใช้งาน" & "เกิน " & mParam("ECO_LIFE_MOF") & " ปี,"
   End Select
   If Right$(strprintcon, 1) = "," Then strprintcon = Left$(strprintcon, Len(strprintcon) - 1)
   strprintcon = strprintcon & "|;"
   Call mVSP.AddTable(strFormat, "", strprintcon, pCol(), , , , , , , True)

   mVSP.FontBold = tmpFontBold
   mVSP.FontSize = tmpFontSize
   mVSP.TableBorder = tmpBorder

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub

'Private Function Operate(Errcode As Long) As Boolean
'On Error GoTo ErrHandle
'Dim i As Long
'Dim strprint As String
'Dim pCol() As Long
'Dim Row_id As Long
'   Operate = False
'
'   If Not GetData(Errcode) Then GoTo BEFORE_EXIT
'   With mVSP
'      .Orientation = C_ORIENTATION
'      .MarginTop = G_MARGINTOP
'      .MarginBottom = G_MARGINBOTTOM
'      .MarginLeft = G_MARGINLEFT
'      .MarginRight = G_MARGINRIGHT
'
'      m_PWidth = .PageWidth
'      m_LWidth = m_PWidth - .MarginLeft - .MarginRight
'
'      .FontName = G_FONTNAMEDETAIL
'      .FontSize = 12
'      .FontBold = G_FONTBOLDDETAIL
'
'      flaglastrec = False
'      .StartDoc
'
'      SumORG = 0
'      SumGroup = 0
'
'      For i = 1 To Rowcount
'         Row_id = Row_id + 1
'         .TableBorder = tbAll
'
'         month = Mid$(mArray(i, COL.CONST_REG_EXP_DATE), 4, 2)
'         FlagORG = mArray(i, COL.CONST_Org_FullCode)
'
'         If FlagMonth <> month Then
'
'            FlagMonth = month
'
'            If month <> "10" And month <> "11" And month <> "12" Then
'               month = Mid$(month, 2, 1)
'            End If
'
'            strGroup = "เดือน " & LongMonthTH(month) & " ปี " & Year
'
'            .NewPage
'
'            SumORG = 0
'            SumGroup = 0
'
'         End If
'
'         SumORG = SumORG + 1
'         SumGroup = SumGroup + 1
'
'         .TableBorder = tbAll
'         strprint = Format(i, "#,##0") & "|" & _
'            LongMonthTH(month) & "|" & _
'            mArray(i, COL.CONST_Org_FullCode) & "|" & _
'            mArray(i, COL.CONST_DOH_NO) & "|" & _
'            mArray(i, COL.CONST_LICENSE_NUM) & "|" & _
'            mArray(i, COL.CONST_REG_EXP_DATE) & "|" & _
'            mArray(i, COL.CONST_EQ_MAKE_NAME) & "|" & _
'            mArray(i, COL.CONST_EQ_MODEL_NAME) & "|" & _
'            mArray(i, COL.CONST_CHASSIS_NUM) & "|" & _
'            mArray(i, COL.CONST_EN_MAKE_NAME) & "|" & _
'            mArray(i, COL.CONST_EN_MODEL) & "|" & _
'            mArray(i, COL.CONST_ENGINE_CUR_NUM) & "|" & _
'            mArray(i, COL.CONST_COST) & ";"
'
'         Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
'
'         If i > 1 And i <> Rowcount Then
'            If FlagORG <> mArray(i + 1, COL.CONST_Org_FullCode) Then
'
'               strprint = "||" & "รวม " & FlagORG & "|" & SumORG & "|" & "คัน/เครื่อง" & "||||||||" & ";"
'               Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
'
'               SumORG = 0
'            End If
'         End If
'
'      Next i
'
'      flaglastrec = True
'      .EndDoc
'
'   End With
'
'   Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)
'
'   Operate = True
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
'   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
'End Function

Private Function Operate(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long

Dim sYear As String

Dim currentOrg As String
Dim currentMonth As String
Dim lastOrg As String
Dim lastMonth As String

Dim sumOrg As Long
Dim sumMonth As Long

   Operate = False

   If Not GetData(Errcode) Then GoTo BEFORE_EXIT
   
   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      .TableBorder = tbAll

      m_PWidth = .PageWidth
      m_LWidth = m_PWidth - .MarginLeft - .MarginRight

      .FontName = G_FONTNAMEDETAIL
      .FontSize = 13
      .FontBold = G_FONTBOLDDETAIL

      flaglastrec = False
      
      .StartDoc
      
      sumOrg = 0
      sumMonth = 0
      
      For i = 1 To RowCount
         lastMonth = currentMonth
         lastOrg = currentOrg
      
         
         If mArray(i, COL.CONST_TAX_MONTH) <> "" Then
            currentMonth = LongMonthTH(val(mArray(i, COL.CONST_TAX_MONTH)))
         Else
            currentMonth = ""
         End If
         
         currentOrg = mArray(i, COL.CONST_ORG_FULLCODE)
         sYear = Right$(mArray(i, COL.CONST_REG_EXP_DATE), 4)
         
         If currentOrg <> lastOrg Then
            If i > 1 Then
               strprint = "||รวม " & lastOrg & "|" & FormatNumberEx(sumOrg, 0) & "|" & "คัน/เครื่อง" & "||||||||;"
               Call .AddExportCol(currentMonth)
               Call .AddTable(DETAIL_FORMAT, "", strprint, pCol())
            End If
            
            sumOrg = 0
         End If
         
         If currentMonth <> lastMonth Then
            If i > 1 Then
               .TableBorder = tbNone
               
               strprint = "รวมเดือน " & lastMonth & "|" & FormatNumberEx(sumMonth, 0) & "|" & "คัน/เครื่อง" & "|;"
               Call .AddExportCol(lastMonth)
               Call .AddTable(SUM_FORMAT, "", strprint, pCol())
               
               .TableBorder = tbAll
               
               strGroupHeader = "เดือน " & currentMonth
               .NewPage
            End If
            
            sumMonth = 0
         End If

         sumOrg = sumOrg + 1
         sumMonth = sumMonth + 1
         
         .TableBorder = tbAll
         strprint = Format(i, "#,##0") & "|" & _
            "|" & _
            mArray(i, COL.CONST_ORG_FULLCODE) & "|" & _
            mArray(i, COL.CONST_DOH_NO) & "|" & _
            mArray(i, COL.CONST_LICENSE_NUM) & "|" & _
            mArray(i, COL.CONST_REG_EXP_DATE) & "|" & _
            mArray(i, COL.CONST_EQ_MAKE_NAME) & "|" & _
            mArray(i, COL.CONST_EQ_MODEL_NAME) & "|" & _
            mArray(i, COL.CONST_CHASSIS_NUM) & "|" & _
            mArray(i, COL.CONST_EN_MAKE_NAME) & "|" & _
            mArray(i, COL.CONST_EN_MODEL) & "|" & _
            mArray(i, COL.CONST_ENGINE_CUR_NUM) & "|" & _
            mArray(i, COL.CONST_STATUS) & ";"
         Call .AddExportCol(currentMonth)
            
         Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pCol(), "0|0|0|0|0|0|0|0.9|0.85|0.95|0.95|0.9|0")
         
      Next i

      strprint = "||รวม " & currentOrg & "|" & FormatNumberEx(sumOrg, 0) & "|" & "คัน/เครื่อง" & "||||||||;"
      Call .AddExportCol(currentMonth)
      Call .AddTable(DETAIL_FORMAT, "", strprint, pCol())
      
      .TableBorder = tbNone
      
      strprint = "รวมเดือน " & currentMonth & "|" & FormatNumberEx(sumMonth, 0) & "|" & "คัน/เครื่อง" & "|;"
      Call .AddTable(SUM_FORMAT, "", strprint, pCol())
      
      .TableBorder = tbAll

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
   Dim selectedCount As Long

   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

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
   
   If mParam("FROM_MONTH") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_MONTH", mParam("FROM_MONTH")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "FROM_MONTH", "") Then GoTo BEFORE_EXIT
   End If
   If mParam("TO_MONTH") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_MONTH", mParam("TO_MONTH")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "TO_MONTH", "") Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", mParam("SRH_OPTION")) Then GoTo BEFORE_EXIT
   
   If mParam("SRH_OPTION") = "1" Then
      If Not SASDAddVar(gSaSc, pSASD, "ECO_LIFE_MOF", "") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "ECO_LIFE_MOF", mParam("ECO_LIFE_MOF")) Then GoTo BEFORE_EXIT
   End If
   
   

   '================== DETAIL ==================
   
  
   
   mConditionName = ""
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
   

   
   
   If Not SASDAddVar(gSaSc, pSASD, "REG_TYPE_COUNT", selectedCount) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_RepEMSR134", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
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
   ReDim pData(0 To COL.CONST_COL_COUNT - 1) As String

   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   Set mArray = New CgrdArray
   Call mArray.init(COL.CONST_COL_COUNT)
   Call mArray.Clear

   For i = 0 To RowCount - 1
      Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
   
      pData(COL.CONST_ORG_FULLCODE) = Format_Org(pDataReturn(COL.CONST_ORG_FULLCODE))
      pData(COL.CONST_DOH_NO) = Format_DohId(pDataReturn(COL.CONST_DOH_NO))
      pData(COL.CONST_LICENSE_NUM) = pDataReturn(COL.CONST_LICENSE_NUM)
      pData(COL.CONST_REG_EXP_DATE) = ThaiDate(pDataReturn(COL.CONST_REG_EXP_DATE), False)
      pData(COL.CONST_EQ_MAKE_NAME) = pDataReturn(COL.CONST_EQ_MAKE_NAME)
      pData(COL.CONST_EQ_MODEL_NAME) = pDataReturn(COL.CONST_EQ_MODEL_NAME)
      pData(COL.CONST_CHASSIS_NUM) = pDataReturn(COL.CONST_CHASSIS_NUM)
      pData(COL.CONST_EN_MAKE_NAME) = pDataReturn(COL.CONST_EN_MAKE_NAME)
      pData(COL.CONST_EN_MODEL) = pDataReturn(COL.CONST_EN_MODEL)
      pData(COL.CONST_ENGINE_CUR_NUM) = pDataReturn(COL.CONST_ENGINE_CUR_NUM)
      pData(COL.CONST_STATUS) = pDataReturn(COL.CONST_STATUS)
      pData(COL.CONST_TAX_MONTH) = pDataReturn(COL.CONST_TAX_MONTH)
      pData(COL.CONST_COST) = pDataReturn(COL.CONST_COST)
     
      mArray.Add pData()
   Next i
   
   strGroupHeader = "เดือน " & LongMonthTH(val(mArray(1, COL.CONST_TAX_MONTH)))
   
   GetData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   
   Dim strprint As String
   Dim pCol() As Long
   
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
   Set mArrayRegType = RHS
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


