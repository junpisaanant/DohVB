VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR138"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR138"
Private Const SCREEN_ID = "EMSR138"
Private Const TITLE_NAME = "ส่วนบริหารเครื่องจักรกล สำนักเครื่องกลและสื่อสาร"
Private Const TITLE_NAME2 = "รายงานหมายเลขเครื่องยนต์ไม่ตรงกับที่จดทะเบียนครั้งแรก"
Private Const C_ORIENTATION = orPortrait
Private mReportCode As String
Private Const C_HEAD_FILE_FORMAT As String = "<15|^65|>20;"

Private Const CONST_ADJ_Y = 90
Private Const COLUMN_FORMAT1  As String = "^4|^8|^8|^12|^10|^12|^12|^12|^23;"
Private Const COLUMN_ORG_ID  As String = "<4|96;"
Private Const DETAIL_FORMAT  As String = "^4|^8|^8|^12|<10|<12|<12|<12|<23;"

Private Const CONST_COL_COUNT = 8
Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_CHASSIS_NUM = 2
Private Const CONST_ENGINE_CUR_NUM = 3
Private Const CONST_LICENSE_NUM = 4
Private Const CONST_OWN_ORG_NAME = 5
Private Const CONST_RENT_ORG_NAME = 6
Private Const CONST_RENT_GROUP_NAME = 7

Private RENT_GROUP_NAME As String
Private EQ_TYPE_NAME As String
Private EQ_CAP_NAME As String
Private EQ_MAKE_NAME As String
Private EQ_MODEL_NAME As String
Private Quantity As String
Private COST As String
Private TOTAL_PRICE As String
Private GET_FROM As String
Private EQ_CON_NO As String
Private PART_REQUEST_NO As String
Private DOC_DATE As String
Private PART_REQUEST_DATE As String
Private RECEIPT_DATE As String
Private LICENSE_DATE As String
Private SIGN_CREATE_NAME As String
Private SIGN_CREATE_POS As String
Private SIGN_VERIFY_NAME As String
Private SIGN_VERIFY_POS As String

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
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

Private mShow2Column As Boolean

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

Public Property Let Show2Column(values As Boolean)
   mShow2Column = values
End Property

Public Property Let ReportCode(values As String)
   mReportCode = values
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

   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errCode As Long) As Boolean
   On Error GoTo ErrHandle

   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
   On Error GoTo ErrHandle

   If mvsp Is Nothing Then Exit Function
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

   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mvsp_EndPage()
   On Error GoTo ErrHandle

   If mvsp.SaveFile Then
      If Not mvsp.CancelPrintFile Then mvsp.CancelPrintFile = True
   End If
   If flaglastrec = True Then mvsp.CancelPrintFile = False
   Call PrintFooter
   If mvsp.SaveFile Then
      If mvsp.CancelPrintFile Then mvsp.CancelPrintFile = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mvsp_NewPage()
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
   Dim pcol() As Long
   Dim y1 As Long
   Dim Header_line1 As String
   Dim Header_line2 As String
   Dim Header_line3 As String
   Dim Header_line4 As String
   Dim Header_line5 As String
   Dim Header_line6 As String
   Dim Header_line7 As String
   Dim sTemp As String
   With mvsp
   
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
      
      If RENT_GROUP_NAME <> "" Then
         sTemp = EQ_TYPE_NAME & RENT_GROUP_NAME
      Else
         sTemp = EQ_TYPE_NAME & EQ_CAP_NAME
      End If

      If EQ_TYPE_NAME = "" Then EQ_TYPE_NAME = "-"
      If EQ_CAP_NAME = "" Then EQ_CAP_NAME = "-"
      If EQ_MAKE_NAME = "" Then EQ_MAKE_NAME = "-"
      If EQ_MODEL_NAME = "" Then EQ_MODEL_NAME = "-"
      If Quantity = "" Then Quantity = "-"
      If COST = "" Then COST = "-"
      If TOTAL_PRICE = "" Then TOTAL_PRICE = "-"
      If GET_FROM = "" Then GET_FROM = "-"
      If EQ_CON_NO = "" Then EQ_CON_NO = "-"
      If PART_REQUEST_NO = "" Then PART_REQUEST_NO = "-"
      If DOC_DATE = "" Then DOC_DATE = "-"
      If PART_REQUEST_DATE = "" Then PART_REQUEST_DATE = "-"
      If RECEIPT_DATE = "" Then RECEIPT_DATE = "-"
      If LICENSE_DATE = "" Then LICENSE_DATE = "-"

      ' ======= Default Report Head  ================
      mOverlayY = .currentY
      
      .TableBorder = tbNone
      .FontName = G_FONTNAMEDETAIL
      strDate = Left$(GetServerUserDate(True), 16)
      
      .StartTable
      Header_line1 = "^18|^61|>21;"
      Call .AddTable(Header_line1, "", "||" & ";", pcol(), , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(12, tcFontSize, 1, 3)
      .EndTable
      
      '''''''''HEADER LINE1
      .StartTable
      Header_line1 = "^30|^50|>30;"
      Call .AddTable(Header_line1, "", "|บัญชีหมายเลขรหัสกรมฯ|" & GetReportDateTime & ";", pcol(), , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(12, tcFontSize, 1, 3)
      .EndTable

      '''''''''HEADER LINE2
      
      .FontSize = 14
      .FontBold = True
      Header_line2 = "<100|;"
      
      Call .AddTable(Header_line2, "", "ประเภทรถ " & sTemp & "  ยี่ห้อ " & EQ_MAKE_NAME & "  รุ่น " & EQ_MODEL_NAME & "  จำนวน " & Quantity & " คัน" & " ราคาคันละ " & COST & " บาท" & " รวมเป็นเงิน " & TOTAL_PRICE & " บาท " & "ซื้อจาก " & GET_FROM & "  สัญญาเลขที่ " & EQ_CON_NO & "  ลงวันที่ " & DOC_DATE & "  ใบเบิกเลขที่ " & PART_REQUEST_NO & "  ลงวันที่ " & PART_REQUEST_DATE & "  คณะกรรมการตรวจรับเมื่อวันที่ " & RECEIPT_DATE & "  จดทะเบียนวันที่ " & LICENSE_DATE & "|;", pcol(), , , , , , True, True)
      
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
   Dim pcol() As Long
   Dim tbdTemp As TableBorderSettings
   Dim sTableHead As String
   Dim m_Y2 As Double
   Dim a As Long

   If Not mblnPrintHeader Then Exit Sub
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = 12 'G_FONTSIZEHEADER
   mvsp.FontBold = G_FONTBOLDHEADER
   tbdTemp = mvsp.TableBorder
   dblLastY = mvsp.currentY
   mvsp.TableBorder = tbAll
      
   If mShow2Column = False Then
      sTableHead = "คันที่|หมายเลขรหัสกรมฯ|ทะเบียน|เลขตัวรถ|เลขเครื่องยนต์|ประจำอยู่ที่;"
      Call mvsp.AddTable("^5|^17|^10|^20|^15|^33;", "", sTableHead, pcol(), , , , , False)
   Else
      sTableHead = "คันที่|หมายเลขรหัสกรมฯ|เลขตัวรถ|เลขเครื่องยนต์;"
      Call mvsp.AddTable("^5|^12|^18|^10;", "", sTableHead, pcol(), , , , , False)
   End If
      
   mvsp.TableBorder = tbNone
   mvsp.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errCode As Long) As Boolean
   On Error GoTo ErrHandle

   Dim strSOption As String
   Dim pSASD As Long
   Dim blnEOF As Boolean
   Dim sData As String
   Dim lngRowCount As Long, lngColCount As Long
   Dim pData() As String, pDataReturn() As String
   Dim i As Long
   GetData = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If mParam("EQ_CON_ID") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_ID", Trim(mParam("EQ_CON_ID"))) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("EQ_CON_NO") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_NO", Trim(mParam("EQ_CON_NO"))) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_NO", Trim(mParam("EQ_CON_NO"))) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_RepEMSR138", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
    
   If Not SASDShow_Return_Get(gSaSc, rcode, errCode) Then
      If errCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   lngRowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   lngColCount = val(SASDGetValue(gSaSc, rcode, COL_COUNT))

   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   sData = gSaSc.SASDGetValue(rcode, row_count)
   Rowcount = val(sData)
   Set mArray = New CgrdArray
   mArray.init (CONST_COL_COUNT)
   mArray.Clear
      
   EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
   EQ_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
   EQ_MAKE_NAME = SASDGetValue(gSaSc, rcode, "EQ_MAKE_NAME")
   EQ_MODEL_NAME = SASDGetValue(gSaSc, rcode, "EQ_MODEL_NAME")
   Quantity = SASDGetValue(gSaSc, rcode, "QUANTITY")
   COST = SASDGetValue(gSaSc, rcode, "COST")
   TOTAL_PRICE = SASDGetValue(gSaSc, rcode, "TOTAL_PRICE")
   GET_FROM = SASDGetValue(gSaSc, rcode, "GET_FROM")
   EQ_CON_NO = SASDGetValue(gSaSc, rcode, "EQ_CON_NO")
   PART_REQUEST_NO = SASDGetValue(gSaSc, rcode, "PART_REQUEST_NO")
   DOC_DATE = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   PART_REQUEST_DATE = SASDGetValue(gSaSc, rcode, "PART_REQUEST_DATE")
   RECEIPT_DATE = SASDGetValue(gSaSc, rcode, "RECEIPT_DATE")
   LICENSE_DATE = SASDGetValue(gSaSc, rcode, "LICENSE_DATE")
   SIGN_CREATE_NAME = SASDGetValue(gSaSc, rcode, "SIGN_CREATE_NAME")
   SIGN_CREATE_POS = SASDGetValue(gSaSc, rcode, "SIGN_CREATE_POS")
   SIGN_VERIFY_NAME = SASDGetValue(gSaSc, rcode, "SIGN_VERIFY_NAME")
   SIGN_VERIFY_POS = SASDGetValue(gSaSc, rcode, "SIGN_VERIFY_POS")
   RENT_GROUP_NAME = SASDGetValue(gSaSc, rcode, "RENT_GROUP_NAME")
   
   If Quantity <> "" Then
      Quantity = Format_Number(Quantity, 0, True)
   End If
   If COST <> "" Then
      COST = Format_Number(COST, 2, True)
   End If
   If TOTAL_PRICE <> "" Then
      TOTAL_PRICE = Format_Number(TOTAL_PRICE, 2, True)
   End If
   If DOC_DATE <> "" Then
      DOC_DATE = ThaiDate(DOC_DATE)
   End If
   If PART_REQUEST_DATE <> "" Then
      PART_REQUEST_DATE = ThaiDate(PART_REQUEST_DATE)
   End If
   If RECEIPT_DATE <> "" Then
      RECEIPT_DATE = ThaiDate(RECEIPT_DATE)
   End If
   If LICENSE_DATE <> "" Then
      LICENSE_DATE = ThaiDate(LICENSE_DATE)
   End If

   For i = 0 To Rowcount - 1
      ReDim pDataReturn(CONST_COL_COUNT) As String
      
      Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
      
      pData(CONST_DOH_NO) = Format_DohId(pDataReturn(CONST_DOH_NO - 1))
      pData(CONST_CHASSIS_NUM) = pDataReturn(CONST_CHASSIS_NUM - 1)
      pData(CONST_ENGINE_CUR_NUM) = pDataReturn(CONST_ENGINE_CUR_NUM - 1)
      pData(CONST_LICENSE_NUM) = pDataReturn(CONST_LICENSE_NUM - 1)
      pData(CONST_OWN_ORG_NAME) = pDataReturn(CONST_OWN_ORG_NAME - 1)
      pData(CONST_RENT_ORG_NAME) = pDataReturn(CONST_RENT_ORG_NAME - 1)
      pData(CONST_RENT_GROUP_NAME) = pDataReturn(CONST_RENT_GROUP_NAME - 1)
      
      If i = 0 Then
         RENT_GROUP_NAME = pData(CONST_RENT_GROUP_NAME)
      Else
         RENT_GROUP_NAME = ""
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
   Dim pcol() As Long
   Dim strprint  As String
   Dim strfontsize As String

   strfontsize = mvsp.FontSize
   mvsp.FontName = G_FONTNAMEBOTTOM
   mvsp.FontSize = 12 'G_FONTSIZEBOTTOM
   mvsp.FontBold = G_FONTBOLDBOTTOM
   yy = mvsp.currentY
   XX = mvsp.currentX
   mvsp.currentX = mvsp.MarginLeft
   mvsp.currentY = mvsp.PageHeight - mvsp.MarginBottom + 50
   mvsp.DrawLine mvsp.MarginLeft, mvsp.currentY, mvsp.PageWidth - mvsp.MarginRight, mvsp.currentY
   mvsp.TextAlign = taLeftMiddle
   mvsp.Text = "รหัสรายงาน : " & mReportCode
   mvsp.TextAlign = taCenterMiddle
   mvsp.Text = "กรมทางหลวง"
   mvsp.TextAlign = taRightMiddle
   mvsp.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mvsp.currentX = XX
   mvsp.currentY = yy
   mvsp.FontSize = strfontsize

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Function Operate(errCode As Long) As Boolean
   On Error GoTo ErrHandle

   Dim i As Long
   Dim strprint As String
   Dim strFormat As String
   Dim strFormatData As String
   Dim pcol() As Long
   Dim Row_id As Long
   Dim FormatFooter As String
   Dim y1 As Long
   Dim TextHeight As Double
   Dim RecordHeight As Double

   Operate = False
      
   If Not GetData(errCode) Then GoTo BEFORE_EXIT
   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      '/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc
   
      .FontName = G_FONTNAMEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      flaglastrec = False
      Row_id = 0
         
      If SIGN_CREATE_NAME <> "" Then
         SIGN_CREATE_NAME = "(" & SIGN_CREATE_NAME & ")"
      End If
         
      If SIGN_VERIFY_NAME <> "" Then
         SIGN_VERIFY_NAME = "(" & SIGN_VERIFY_NAME & ")"
      End If
         
      For i = 1 To Rowcount
         .FontSize = 12
         Row_id = Row_id + 1
         If mShow2Column = False Then
            strFormatData = "^5|^17|^10|<20|<15|<33;"
            strprint = Row_id & "|" & _
               mArray(i, CONST_DOH_NO) & "|" & _
               mArray(i, CONST_LICENSE_NUM) & "|" & _
               mArray(i, CONST_CHASSIS_NUM) & "|" & _
               mArray(i, CONST_ENGINE_CUR_NUM) & "|" & _
               mArray(i, CONST_OWN_ORG_NAME) & ";"
         Else
            strFormatData = "^5|^12|<18|<10;"
            strprint = Row_id & "|" & _
               mArray(i, CONST_DOH_NO) & "|" & _
               mArray(i, CONST_CHASSIS_NUM) & "|" & _
               mArray(i, CONST_ENGINE_CUR_NUM) & ";"
         End If
           
         ' Calculate Table
         RecordHeight = 0
         Call CalTable(mvsp, pcol, strFormatData, strprint, RecordHeight)
            
         TextHeight = 0
         strFormat = "^1|^121|^1;"
         Call CalTable(mvsp, pcol, strFormat, "||;", TextHeight)
         Call CalTable(mvsp, pcol, strFormat, "||;", TextHeight)
            
         .FontSize = 12
         .FontBold = True
         strFormat = "^1|^121|^1;"
         Call CalTable(mvsp, pcol, strFormat, "|" & SIGN_VERIFY_NAME & "|;", TextHeight)
         Call CalTable(mvsp, pcol, strFormat, "|" & SIGN_VERIFY_POS & "|;", TextHeight)
      
         strFormat = "^1|^121|^1;"
         Call CalTable(mvsp, pcol, strFormat, "||;", TextHeight)
         Call CalTable(mvsp, pcol, strFormat, "||;", TextHeight)
            
         .FontSize = 12
         .FontBold = False
         strFormat = "^66|^33;"
         Call CalTable(mvsp, pcol, strFormat, "|" & SIGN_CREATE_NAME & ";", TextHeight)
         Call CalTable(mvsp, pcol, strFormat, "|" & SIGN_CREATE_POS & ";", TextHeight)
         Call CalTable(mvsp, pcol, strFormat, "|ผู้กำหนดหมายเลขรหัสกรมฯ;", TextHeight)
            
         strFormat = "^1|^121|^1;"
         Call CalTable(mvsp, pcol, strFormat, "||;", TextHeight)
            
         If .currentY + (RecordHeight * 2) + TextHeight > .PageHeight - .MarginBottom And i + 2 > Rowcount Then
            .NewPage
         End If
         'End Calculate Table
            
         .FontSize = 12
         Call .AddTable(strFormatData, "", strprint, pcol(), , , , , , True, True)
            
         mLastYofPage = mvsp.currentY
      Next i
      flaglastrec = True
      
      .TableBorder = tbNone
      FormatFooter = "^1|^121|^1;"
      Call .AddTable(FormatFooter, "", "||;", pcol(), , , , , , True)
      .TableBorder = tbNone
      FormatFooter = "^1|^121|^1;"
      Call .AddTable(FormatFooter, "", "||;", pcol(), , , , , , True)
      
      .FontSize = 16
      
      FormatFooter = "^14|>25|45|<25|>14;"
      Call .AddTable(FormatFooter, "", "|ผู้ตรวจสอบ|||;", pcol(), , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(12, tcFontSize, 1, 2)

      .penStyle = psDot
      y1 = .currentY
      .currentY = .currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pcol(), FormatFooter, 3, 3)
      .currentY = y1
      .penStyle = psSolid

      FormatFooter = "^1|^121|^1;"
      Call .AddTable(FormatFooter, "", "|" & SIGN_VERIFY_NAME & "|;", pcol(), , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 1)
      Call .TableCell(12, tcFontSize, 1, 1)
     
      FormatFooter = "^1|^121|^1;"
      Call .AddTable(FormatFooter, "", "|" & SIGN_VERIFY_POS & "|;", pcol(), , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 1)
      Call .TableCell(12, tcFontSize, 1, 1)

      FormatFooter = "^1|^121|^1;"
      Call .AddTable(FormatFooter, "", "||;", pcol(), , , , , , True)

      FormatFooter = "^1|^121|^1;"
      Call .AddTable(FormatFooter, "", "||;", pcol(), , , , , , True)
      
      .FontSize = 14
      FormatFooter = "^66|^33;"
      Call .AddTable(FormatFooter, "", "|" & SIGN_CREATE_NAME & ";", pcol(), , , , , , True)
      Call .TableCell(False, tcFontBold, 1, 1)
      Call .TableCell(12, tcFontSize, 1, 1)

      FormatFooter = "^66|^33;"
      Call .AddTable(FormatFooter, "", "|" & SIGN_CREATE_POS & ";", pcol(), , , , , , True)
      Call .TableCell(False, tcFontBold, 1, 1)
      Call .TableCell(12, tcFontSize, 1, 1)
 
      FormatFooter = "^66|^33;"
      Call .AddTable(FormatFooter, "", "|ผู้กำหนดหมายเลขรหัสกรมฯ;", pcol(), , , , , , True)
      Call .TableCell(False, tcFontBold, 1, 1)
      Call .TableCell(12, tcFontSize, 1, 1)
      
      '      FormatFooter = "^1|^121|^1;"
      '      Call .AddTable(FormatFooter, "", "||;", pCol(), , , , , , True)
      
      .EndDoc
      '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With
   
   Call modUtil.PrintOverlayPageNo(mvsp, , mOverlayY)
   
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

