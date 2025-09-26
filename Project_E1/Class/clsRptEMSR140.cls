VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR140"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR140"
Private Const SCREEN_ID = "EMSR140"
Private Const TITLE_NAME = "รายงานแสดงเครื่องจักรกลที่ต้องต่อประกัน"
Private Const C_ORIENTATION = orLandscape
Private Const C_HEAD_FILE_FORMAT As String = "<10|^75|>15;"
Private Const DETAIL_FORMAT = "^4|^11|<8|<11|<7|^6|^10|^5|>6|^9|>6|^9;"
Private Const COLUMN_FORMAT = "^4|^11|^8|^11|^7|^6|^10|^5|^6|^9|^6|^9;"
Private Const TOTAL_FORMAT = "^47|^15|>15|>15;"
Private Const SUM_TOTAL_FORMAT = "^47|^15|>30;"

Private Const CONST_COL_COUNT = 12
Private Const CONST_COL_NUM = 0
Private Const CONST_COL_DOH_NO = 1
Private Const CONST_COL_BRAND = 2
Private Const CONST_COL_CHASSIS_NUM = 3
Private Const CONST_COL_ENGINE_NUM = 4
Private Const CONST_COL_LICENSE_NUM = 5
Private Const CONST_COL_INSUR = 6
Private Const CONST_COL_LOCATION = 7
Private Const CONST_COL_INSUR_LAW_PRICE = 8
Private Const CONST_COL_INSUR_LAW_DATE = 9
Private Const CONST_COL_INSUR_CLS_PRICE = 10
Private Const CONST_COL_INSUR_CLS_DATE = 11

Private mArrayRegType As CgrdArray
Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private flaglastrec As Boolean
Private mNoData As Boolean
Private mConditionName As String
Private mCountVal As String
Private m_PWidth As Long
Private m_LWidth As Long
Private mOverlayY As Double
Private mLastYofPage As Double
Private mSumInsurLawPrice As Double
Private mSumInsurClsPrice As Double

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

Private Function clsReport_ExcelPrint(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errCode As Long) As Boolean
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

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   If Not Operate(errCode) Then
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

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errCode)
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
   Dim strPrint As String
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
      strMonth = frmEMSS126.cboTax_Date(2).Text
      
      strPrint = "ขออนุมัติจัดซื้อ"
      If frmEMSS126.chkInsurLaw.value = Checked Then
         strPrint = strPrint & "ประกันภัยภาคบังคับ (พรบ.)"
      End If
      If frmEMSS126.chkInsurCls.value = Checked Then
         If strPrint <> "" Then
            strPrint = strPrint & " และ"
         End If
         strPrint = strPrint & "ประกันภัยภาคสมัครใจ ("
         If frmEMSS126.cboClsInsurType.Text = modConstants.INSUR_CLS1_PRICE_NAME Then
            strPrint = strPrint & "ประเภท 1"
         ElseIf frmEMSS126.cboClsInsurType.Text = modConstants.INSUR_CLS2_PRICE_NAME Then
            strPrint = strPrint & "ประเภท 2"
         ElseIf frmEMSS126.cboClsInsurType.Text = modConstants.INSUR_CLS3_PRICE_NAME Then
            strPrint = strPrint & "ประเภท 3"
         ElseIf frmEMSS126.cboClsInsurType.Text = modConstants.INSUR_CLS3_PRICE_PLUS_NAME Then
            strPrint = strPrint & "ประเภท 3 พลัส"
         Else
            strPrint = strPrint & "ทั้งหมด"
         End If
         strPrint = strPrint & ")"
      End If
      strPrint = strPrint & " เดือน " & strMonth & " " & frmEMSS126.txtYear140.Text
      If mCountVal = "" Then
         mCountVal = 0
      End If
      strPrint = strPrint & " จำนวน " & mCountVal & " คัน"
      
      strDate = GetServerUserDate(True)
      ' ======= Default Report Head  ================
      .TableBorder = tbNone
      .FontName = G_FONTNAMETOP
      'Call PrintHeaderGlobal(mVSP, TITLE_NAME, strPrint, "")
      
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME & "|" & ";", pCol(), , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & strPrint & "|" & GetReportDateTime & ";", pCol(), , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
      
      If Not mNoData Then
         .FontSize = 12
         If strSortItem <> "" Then
            Call .AddTable("<100|;", "", mConditionName & " และ" & strSortItem & "|;", pCol)
         Else
            Call .AddTable("<100|;", "", mConditionName & "|;", pCol)
         End If
      Else
         .FontSize = 12
         Call .AddTable("<100|;", "", "เงื่อนไขรหัสจดทะเบียน : |;", pCol)
      End If
      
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
Dim sColumn_Format As String
Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim pCurY As Long
Dim lngstartY As Long

   If Not mblnPrintHeader Then Exit Sub

   tbdTemp = mVSP.TableBorder
   lngstartY = mVSP.currentY
   
   mVSP.TableBorder = tbNone
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   pCurY = mVSP.currentY
   
   mVSP.TableBorder = tbColumns
   mVSP.FontName = G_SRH_FONTNAMEHEADER
   mVSP.FontSize = 12
   mVSP.FontBold = G_SRH_FONTBOLDHEADER
   
   sColumn_Format = "^4|^11|^8|^11|^7|^6|^10|^5|^15|^15;"
   sTableHead = "ลำดับ|หมายเลขกรม|ยี่ห้อ|เลขตัวรถ|เลขเครื่องยนต์|เลข|ประเภทรถยนต์|Location|ภาคบังคับ|ภาคสมัครใจ;"
   Call mVSP.AddTable(sColumn_Format, "", sTableHead, pCol(), , , , , , , True)
   Call DrawLineHorizonSpecial(mVSP, pCol(), sColumn_Format, 9, 10)
   sTableHead = "ที่|||||ทะเบียน|ตามเบี้ยประกัน|" & Right(mParam("YEAR"), 2) & "|ราคา(บาท)|ระยะเวลาคุ้มครอง|ราคา(บาท)|ระยะเวลาคุ้มครอง;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , , , True)
   
   mVSP.DrawLine mVSP.MarginLeft, pCurY, mVSP.MarginLeft, mVSP.currentY
   mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, pCurY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   
   mVSP.TableBorder = tbdTemp
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle
GetData = False

Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim Rowcount As Long
Dim pData() As String
Dim i As Long
Dim selectedCount As Long
Dim lngData As Long
Dim outData As String
Dim sEffDate As String
Dim sExpDate As String
Dim sColDate As String
Dim sTmp As String
Dim blnEOF As Boolean
Dim pCol() As Long

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If mParam("MONTH") <> "" Then      ' เดือนที่ครบเวลาคุ้มครอง
      If Not SASDAddVar(gSaSc, pSASD, "MONTH", mParam("MONTH")) Then GoTo BEFORE_EXIT
   End If
   If mParam("YEAR") <> "" Then      ' ปี พ.ศ.
      If Not SASDAddVar(gSaSc, pSASD, "YEAR", mParam("YEAR")) Then GoTo BEFORE_EXIT
   End If
   If mParam("REG_TYPE_ID") <> "" Then   ' รหัสอ้างอิงทะเบียน
      If Not SASDAddVar(gSaSc, pSASD, "REG_TYPE_ID", mParam("REG_TYPE_ID")) Then GoTo BEFORE_EXIT
   End If
   If mParam("INSUR_TYPE") <> "" Then      ' ประเภทกรมธรรม์
      If Not SASDAddVar(gSaSc, pSASD, "INSUR_TYPE", mParam("INSUR_TYPE")) Then GoTo BEFORE_EXIT
   End If
   If mParam("INSUR_CLS_TYPE") <> "" Then      ' ภาคสมัครใจ ชั้น ที่
      If Not SASDAddVar(gSaSc, pSASD, "INSUR_CLS_TYPE", mParam("INSUR_CLS_TYPE")) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mParam("SERVICE_OPTION")) Then GoTo BEFORE_EXIT
   If mParam("ECO_LIFE_MOF") <> "" Then  ' อายุการใช้งาน
      If Not SASDAddVar(gSaSc, pSASD, "ECO_LIFE_MOF", mParam("ECO_LIFE_MOF")) Then GoTo BEFORE_EXIT
   End If
   If mParam("ORG_CODE_FR") <> "" Then      ' ศูนย์ฯต้นสังกัดฯ จาก
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", mParam("ORG_CODE_FR")) Then GoTo BEFORE_EXIT
   End If
   If mParam("ORG_CODE_TO") <> "" Then      ' ศูนย์ฯต้นสังกัดฯ ถึง
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", mParam("ORG_CODE_TO")) Then GoTo BEFORE_EXIT
   End If
   
   mNoData = False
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
   
   If Not SASDAddVar(gSaSc, pSASD, "REG_TYPE_COUNT", selectedCount) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_RepEMSR140", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, errCode) Then
      If errCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         mNoData = True
         GoTo BEFORE_EXIT
      End If
   End If
      
   mArray.Clear
   sData = gSaSc.SASDGetValue(rcode, row_count)
   Rowcount = val(sData)
   sData = gSaSc.SASDGetValue(rcode, "DOH_COUNT")
   mCountVal = val(sData)
   
   lngData = 1

   Set mArray = New CgrdArray
   mArray.init (CONST_COL_COUNT)
   mArray.Clear
   mSumInsurLawPrice = 0
   mSumInsurClsPrice = 0
   For i = 0 To Rowcount - 1
      lngData = 1
      outData = SASDGetValue_Array(gSaSc, rcode, "REC", i)
      ReDim pData(0 To CONST_COL_COUNT - 1) As String
      
      pData(CONST_COL_NUM) = i + 1
      pData(CONST_COL_DOH_NO) = Trim$(GetParam(outData, lngData, blnEOF))
      pData(CONST_COL_BRAND) = Trim$(GetParam(outData, lngData, blnEOF))
      pData(CONST_COL_CHASSIS_NUM) = Trim$(GetParam(outData, lngData, blnEOF))
      pData(CONST_COL_ENGINE_NUM) = Trim$(GetParam(outData, lngData, blnEOF))
      pData(CONST_COL_LICENSE_NUM) = Trim$(GetParam(outData, lngData, blnEOF))
      pData(CONST_COL_INSUR) = Trim$(GetParam(outData, lngData, blnEOF))
      pData(CONST_COL_LOCATION) = Trim$(GetParam(outData, lngData, blnEOF))
      sTmp = Trim$(GetParam(outData, lngData, blnEOF))
      If sTmp <> "" Then
         mSumInsurLawPrice = mSumInsurLawPrice + CInt(sTmp)
         sTmp = Format_Money(sTmp)
         If sTmp = "-" Then
            sTmp = ""
         End If
      End If
      pData(CONST_COL_INSUR_LAW_PRICE) = sTmp
      sEffDate = Trim$(GetParam(outData, lngData, blnEOF))
      sExpDate = Trim$(GetParam(outData, lngData, blnEOF))
      sColDate = ""
      If sEffDate <> "" And sExpDate <> "" Then
         If Right(sEffDate, 2) <> Right(sExpDate, 2) Then
            sColDate = modDate.ThaiShortDateShortYear(sEffDate) & " - " & modDate.ThaiShortDateShortYear(sExpDate)
         ElseIf Mid(sEffDate, 6, 2) <> Mid(sExpDate, 6, 2) Then
            If CInt(Right(sExpDate, 2)) > 9 Then
               sColDate = modDate.ThaiShortDateShortYear(sEffDate) & " - " & Mid(modDate.ThaiShortDateShortYear(sExpDate), 4)
            Else
               sColDate = modDate.ThaiShortDateShortYear(sEffDate) & " - " & Mid(modDate.ThaiShortDateShortYear(sExpDate), 3)
            End If
         Else
            sColDate = modDate.ThaiShortDateShortYear(sEffDate) & " - " & Right(modDate.ThaiShortDateShortYear(sExpDate), 2)
         End If
      ElseIf sEffDate <> "" And sExpDate = "" Then
         sColDate = modDate.ThaiShortDateShortYear(sEffDate)
      ElseIf sEffDate = "" And sExpDate <> "" Then
         sColDate = modDate.ThaiShortDateShortYear(sExpDate)
      End If
      pData(CONST_COL_INSUR_LAW_DATE) = sColDate
      sTmp = Trim$(GetParam(outData, lngData, blnEOF))
      If sTmp <> "" Then
         mSumInsurClsPrice = mSumInsurClsPrice + CInt(sTmp)
         sTmp = Format_Money(sTmp)
         If sTmp = "-" Then
            sTmp = ""
         End If
      End If
      pData(CONST_COL_INSUR_CLS_PRICE) = sTmp
      sEffDate = Trim$(GetParam(outData, lngData, blnEOF))
      sExpDate = Trim$(GetParam(outData, lngData, blnEOF))
      sColDate = ""
      If sEffDate <> "" And sExpDate <> "" Then
         If Right(sEffDate, 2) <> Right(sExpDate, 2) Then
            sColDate = modDate.ThaiShortDateShortYear(sEffDate) & " - " & modDate.ThaiShortDateShortYear(sExpDate)
         ElseIf Mid(sEffDate, 6, 2) <> Mid(sExpDate, 6, 2) Then
            If CInt(Right(sExpDate, 2)) > 9 Then
               sColDate = modDate.ThaiShortDateShortYear(sEffDate) & " - " & Mid(modDate.ThaiShortDateShortYear(sExpDate), 4)
            Else
               sColDate = modDate.ThaiShortDateShortYear(sEffDate) & " - " & Mid(modDate.ThaiShortDateShortYear(sExpDate), 3)
            End If
         Else
            sColDate = modDate.ThaiShortDateShortYear(sEffDate) & " - " & Right(modDate.ThaiShortDateShortYear(sExpDate), 2)
         End If
      ElseIf sEffDate <> "" And sExpDate = "" Then
         sColDate = modDate.ThaiShortDateShortYear(sEffDate)
      ElseIf sEffDate = "" And sExpDate <> "" Then
         sColDate = modDate.ThaiShortDateShortYear(sExpDate)
      End If
      pData(CONST_COL_INSUR_CLS_DATE) = sColDate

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

Private Function Operate(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strPrint As String
Dim pCol() As Long
Dim Row_id As Long
Dim nSize As Long
Dim sDetail As String

Operate = False

   If Not GetData(errCode) Then GoTo BEFORE_EXIT
   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mVSP.PageWidth
      m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
      
      flaglastrec = False
      
      .StartDoc

      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      nSize = mArray.ItemCount
      For i = 1 To nSize
         strPrint = mArray(i, CONST_COL_NUM) & "|" & mArray(i, CONST_COL_DOH_NO) & "|" & _
                          mArray(i, CONST_COL_BRAND) & "|" & mArray(i, CONST_COL_CHASSIS_NUM) & "|" & _
                          mArray(i, CONST_COL_ENGINE_NUM) & "|" & mArray(i, CONST_COL_LICENSE_NUM) & "|" & _
                          mArray(i, CONST_COL_INSUR) & "|" & mArray(i, CONST_COL_LOCATION) & "|" & _
                          mArray(i, CONST_COL_INSUR_LAW_PRICE) & "|" & mArray(i, CONST_COL_INSUR_LAW_DATE) & "|" & _
                          mArray(i, CONST_COL_INSUR_CLS_PRICE) & "|" & mArray(i, CONST_COL_INSUR_CLS_DATE) & ";"
      
         'Call .AddTable(DETAIL_FORMAT, "", strPrint, pCol(), , , , , , True, True)
         Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "0|0|0|0|0|0|0|0|0|0.8|0|0.8")
         
         mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
         mLastYofPage = mVSP.currentY
      Next i
      
      If nSize > 0 Then
         .TableBorder = tbColumns
         strPrint = "|ราคาประกันภัย|" & Format_Money(CStr(mSumInsurLawPrice)) & "|" & Format_Money(CStr(mSumInsurClsPrice)) & ";"
         Call .AddTable(TOTAL_FORMAT, "", strPrint, pCol(), , , , , , , True)
         Call DrawLineHorizonSpecial(mVSP, pCol(), TOTAL_FORMAT, 2, 4)
         mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, mLastYofPage, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
         mLastYofPage = mVSP.currentY
      
         .TableBorder = tbColumns
         strPrint = "|รวมราคาประกันภัย|" & Format_Money(CStr(mSumInsurLawPrice + mSumInsurClsPrice)) & ";"
         Call .AddTable(SUM_TOTAL_FORMAT, "", strPrint, pCol(), , , , , , , True)
         Call DrawLineHorizonSpecial(mVSP, pCol(), SUM_TOTAL_FORMAT, 2, 3)
         mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, mLastYofPage, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
         mLastYofPage = mVSP.currentY
      End If


      flaglastrec = True
      
      .EndDoc
   End With
   
   Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)

DEBUG_EXT:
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
Dim strPrint  As String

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
