VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR101"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False


Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR101"
Private Const SCREEN_ID = "EMSR101"
Private Const TITLE_NAME = "ทะเบียนคุมทรัพย์สิน"
Private Const TITLE_NAME2 = "ประวัติการซ่อมบำรุงรักษาทรัพย์สิน"
Private Const STR_EMS_NAME = "กรมทางหลวง"
Private Const C_ORIENTATION = orLandscape
Private Const C_HEAD_FILE_FORMAT As String = "<25|^50|>25;"

Private Const REPORT_HEADER_1 As String = "<67|<33 ;"
Private Const REPORT_HEADER_2 As String = "<25|<25|<28|<22 ;"
Private Const REPORT_HEADER_3 As String = "<50|<50 ;"
Private Const REPORT_HEADER_4 As String = "<100 ;"

Private Const COLUMN_FORMAT  As String = "!^7|^10|^19|^6|^8|^9|^5|^8|^9|^9|^9|^!14;"
Private Const DETAIL_FORMAT  As String = "^7|<10|<19|^6|>8|>9|^5|>8|>9|>9|>9|^!14;"
Private Const DETAIL2_FORMAT As String = "^7|^10|^19|^6|^8|^9|^5|^8|^9|^9|^9|^!14;"

Private Const COLUMN_FORMAT2  As String = "^7|^15|^30|^15|^33;"
Private Const DETAIL_FORMAT2  As String = "^7|^15|<30|>15|>33;"


Private CONST_EQ_TYPE_NAME As String
Private CONST_DOH_NO As String
Private CONST_EQ_CAP_NAME As String
Private CONST_EQ_MAKE_NAME As String
Private CONST_EQ_MODEL_NAME As String
Private CONST_ORG_NAME As String
Private CONST_SUP_DON_NAME As String
Private CONST_SUP_DON_ADDR As String
Private CONST_EQ_MONEY_TYPE_NAME As String
Private CONST_REF_TYPE_NAME As String
Private CONST_RECEIPT_DATE As String
Private CONST_EQ_CON_NO As String
Private CONST_DETAIL As String
Private CONST_QTY As Long
Private CONST_COST As Double
Private CONST_EQ_SUM As Double
Private CONST_LIFE_DOH As String
Private CONST_OWNER_ORG_NAME As String
Private CONST_DISPOSAL_DATE As String
'
Private CONST_RENT_GROUP_NAME As String
Private CONST_LICENSE_NUM As String
Private CONST_CHASSIS_NUM As String
Private CONST_ENGINE_NUM As String
Private CONST_DEPREC_TYPE As String
Private CONST_OVERHAUL_ORDER_NO As String

'ข้อมูลค่าเสื่อมราคา
Private Const CONST_DEPREC_COL_COUNT = 9
Private Const CONST_DEPREC_BUDGET_YEAR = 0
Private Const CONST_DEPREC_ECO_LIFE_DOH = 1
Private Const CONST_DEPREC_VALUE = 2
Private Const CONST_DEPREC_ACCR = 3
Private Const CONST_ASSET_NET_VALUE = 4
Private Const CONST_DEPREC_DATE = 5
Private Const CONST_DEPREC_DETAIL = 6
Private Const CONST_DEPREC_RATE = 7
Private Const CONST_DEPREC_REMARK = 8

'ข้อมูลค่าเสื่อมราคา (ปรับปรุงสภาพ)
Private Const CONST_OH_DEPREC_COL_COUNT = 12
Private Const CONST_OH_DEPREC_BUDGET_YEAR = 0
Private Const CONST_OH_DEPREC_RECEIPT_DATE = 1
Private Const CONST_OH_DEPREC_ORDER_NO = 2
Private Const CONST_OH_DEPREC_ASSET_OF_MONTH = 3
Private Const CONST_OH_DEPREC_ECO_LIFE_DOH = 4
Private Const CONST_OH_DEPREC_VALUE = 5
Private Const CONST_OH_DEPREC_ACCR = 6
Private Const CONST_OH_ASSET_NET_VALUE = 7
Private Const CONST_OH_DEPREC_DATE = 8
Private Const CONST_OH_DEPREC_DETAIL = 9
Private Const CONST_OH_DEPREC_RATE = 10
Private Const CONST_OH_DEPREC_REMARK = 11

'ข้อมูลประวัติการซ่อม
Private Const CONST_COL_COUNT2 = 4
Private Const CONST_ID = 0
Private Const CONST_IN_REPAIR_DATE = 1
Private Const CONST_REPAIR_DESC = 2
Private Const CONST_SUM_EXPENSE = 3

Private mArray As CgrdArray
Private mArray2 As CgrdArray
Private mOHArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mCurY As Double
Dim Rowcount As Long
Dim pDataReturn() As String
Dim pDataReturn2() As String
Dim pOHDataReturn() As String
Dim pData() As String
Dim pData2() As String
Dim pOHData() As String
Dim mcurrentPage As Long
Dim oldRepair_date As String
Dim mDOH_NO As String
Dim flaglastrec As Boolean
Dim flaglastrec1 As Boolean
Dim flgsave_pr_Head1 As Boolean
Dim mOVERHAUL_ORDER_NO As Long

Private mOverleyY As Double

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
   Set mArray2 = Nothing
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
   Set mArray2 = New CgrdArray
   If Not Operate(ErrCode) Then
      Previews = False
   Else
      Previews = True
   End If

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
   Dim strYear As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   Dim pCol() As Long

   With mVSP
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub

      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If

      mOverleyY = .currentY

      ' ======= Default Report Head  ================

      .TableBorder = tbNone

      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP

      .TextAlign = taCenterTop
      If mcurrentPage = 1 Then
         Call modUtil.PrintHeaderGlobal(mVSP, TITLE_NAME, "", "", G_FONTSIZETOP, True)
      Else
         Call modUtil.PrintHeaderGlobal(mVSP, TITLE_NAME2, "", "", G_FONTSIZETOP, True)
      End If

      .FontName = G_FONTNAMEBOTTOM
      .FontSize = G_FONTSIZEBOTTOM
      .FontBold = G_FONTBOLDBOTTOM

      If mcurrentPage = 1 Then
         If flaglastrec1 = False Then
            'Call Print_Head_1
            Call PrintHeader
         Else
            Call Print_Head_1
            Call PrintHeader
         End If
      End If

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
Dim strFormat As String
Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim stmp As String

   stmp = "!^8|^10|^19|^6|^8|^9|^5|^8|^9|^9|^9|^!14;"
   If Not mblnPrintHeader Then Exit Sub

   mCurY = mVSP.currentY
   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = 12 'G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbColumns

   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   sTableHead = "วัน เดือน ปี|ที่เอกสาร|รายการ|จำนวน|ราคาต่อ|มูลค่ารวม|อายุ|อัตราค่าเสื่อม|ค่าเสื่อมราคา|ค่าเสื่อมราคา|มูลค่าสุทธิ|หมายเหตุ;"
   Call mVSP.AddTable(stmp, "", sTableHead, pCol(), , , , , False)

   sTableHead = "|||หน่วย|หน่วย / ชุด||ใช้งาน|ราคา|ประจำปี|สะสม||;"
   Call mVSP.AddTable(stmp, "", sTableHead, pCol(), , , , , False)

   sTableHead = "||||/กลุ่ม |||" & "(ราย" & CONST_DEPREC_TYPE & ")|" & "|||;"
   Call mVSP.AddTable(stmp, "", sTableHead, pCol())

   mVSP.DrawLine mVSP.MarginLeft, mCurY, mVSP.MarginLeft, mVSP.currentY
   Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, 12)
   Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, mVSP.currentY, mCurY)
   mVSP.TableBorder = tbNone

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader2()
On Error GoTo ErrHandle
Dim strFormat As String
Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String

   If Not mblnPrintHeader Then Exit Sub

   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = 12 'G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   sTableHead = "ครั้งที่|วัน เดือน ปี|รายการ|จำนวนเงิน|หมายเหตุ;"
   Call mVSP.AddTable(COLUMN_FORMAT2, "", sTableHead, pCol(), , , , , False)

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader2")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader2", gErrhandler.LastErrMsg
End Sub

Private Function GetData(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim lngRowCount As Long, lngColCount As Long
Dim i As Long
Dim strprint As String
Dim pCol() As Long
   GetData = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_ID", mParam("DOH_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_RepEMSR101_2", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, ErrCode) Then
      If ErrCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If

   CONST_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
   CONST_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   CONST_EQ_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
   CONST_EQ_MAKE_NAME = SASDGetValue(gSaSc, rcode, "EQ_MAKE_NAME")
   CONST_EQ_MODEL_NAME = SASDGetValue(gSaSc, rcode, "EQ_MODEL_NAME")
   CONST_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   CONST_SUP_DON_NAME = SASDGetValue(gSaSc, rcode, "SUP_DON_NAME")
   CONST_SUP_DON_ADDR = SASDGetValue(gSaSc, rcode, "SUP_DON_ADDR")
   CONST_EQ_MONEY_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_MONEY_TYPE_NAME")
   CONST_REF_TYPE_NAME = SASDGetValue(gSaSc, rcode, "REF_TYPE_NAME")
   CONST_RECEIPT_DATE = SASDGetValue(gSaSc, rcode, "RECEIPT_DATE")
   CONST_EQ_CON_NO = SASDGetValue(gSaSc, rcode, "EQ_CON_NO")
   CONST_DETAIL = SASDGetValue(gSaSc, rcode, "DETAIL")
   CONST_QTY = SASDGetValue(gSaSc, rcode, "QTY")
   CONST_COST = SASDGetValue(gSaSc, rcode, "COST")
   CONST_EQ_SUM = SASDGetValue(gSaSc, rcode, "EQ_SUM")
   CONST_LIFE_DOH = SASDGetValue(gSaSc, rcode, "ECO_LIFE_DOH")
   CONST_OWNER_ORG_NAME = SASDGetValue(gSaSc, rcode, "OWNER_ORG_NAME")

   CONST_RENT_GROUP_NAME = SASDGetValue(gSaSc, rcode, "RENT_GROUP_NAME")
   CONST_LICENSE_NUM = SASDGetValue(gSaSc, rcode, "LICENSE_NUM")
   CONST_CHASSIS_NUM = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
   CONST_ENGINE_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_NUM")
   CONST_DEPREC_TYPE = SASDGetValue(gSaSc, rcode, "DEPREC_TYPE")
   CONST_OVERHAUL_ORDER_NO = SASDGetValue(gSaSc, rcode, "OVERHAUL_ORDER_NO")
   CONST_DISPOSAL_DATE = SASDGetValue(gSaSc, rcode, "DISPOSAL_DATE")
   
   CONST_DETAIL = CONST_RENT_GROUP_NAME & vbCrLf & _
                  "ยี่ห้อ " & CONST_EQ_MAKE_NAME & vbCrLf & _
                  "หมายเลขทะเบียนรถ " & CONST_LICENSE_NUM & vbCrLf & _
                  "หมายเลขตัวรถ " & CONST_CHASSIS_NUM & vbCrLf & _
                  "หมายเลขเครื่องยนต์ " & CONST_ENGINE_NUM

   mDOH_NO = CONST_DOH_NO
   mOVERHAUL_ORDER_NO = val(CONST_OVERHAUL_ORDER_NO)
   
   'ข้อมูลค่าเสื่อมราคา
   lngRowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, rcode, "COL_COUNT"))
   If lngRowCount > 0 Then
      ReDim pDataReturn(0 To lngColCount - 1) As String
      ReDim pData(0 To CONST_DEPREC_COL_COUNT - 1) As String

      sData = gSaSc.SASDGetValue(rcode, row_count)
      Rowcount = val(sData)
      Set mArray = New CgrdArray
      mArray.init (CONST_DEPREC_COL_COUNT)
      For i = 0 To Rowcount - 1
         Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
         pData(CONST_DEPREC_BUDGET_YEAR) = pDataReturn(CONST_DEPREC_BUDGET_YEAR)
         pData(CONST_DEPREC_ECO_LIFE_DOH) = pDataReturn(CONST_DEPREC_ECO_LIFE_DOH)
         pData(CONST_DEPREC_VALUE) = pDataReturn(CONST_DEPREC_VALUE)
         pData(CONST_DEPREC_ACCR) = pDataReturn(CONST_DEPREC_ACCR)
         pData(CONST_ASSET_NET_VALUE) = pDataReturn(CONST_ASSET_NET_VALUE)
         pData(CONST_DEPREC_DATE) = pDataReturn(CONST_DEPREC_DATE)
         pData(CONST_DEPREC_DETAIL) = pDataReturn(CONST_DEPREC_DETAIL)
         pData(CONST_DEPREC_RATE) = pDataReturn(CONST_DEPREC_RATE)
         pData(CONST_DEPREC_REMARK) = pDataReturn(CONST_DEPREC_REMARK)
         mArray.Add pData()
      Next i
   End If

   'ข้อมูลค่าเสื่อมราคา (ปรับปรุงสภาพ)
   lngRowCount = val(SASDGetValue(gSaSc, rcode, "OH_ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, rcode, "OH_COL_COUNT"))
   If lngRowCount > 0 Then
      ReDim pOHDataReturn(0 To lngColCount - 1) As String
      ReDim pOHData(0 To CONST_OH_DEPREC_COL_COUNT - 1) As String

      sData = gSaSc.SASDGetValue(rcode, "OH_ROW_COUNT")
      Rowcount = val(sData)
      Set mOHArray = New CgrdArray
      mOHArray.init (CONST_OH_DEPREC_COL_COUNT)
      For i = 0 To Rowcount - 1
         Call GetData_Record_Array(gSaSc, rcode, pOHDataReturn, i, "OH_RECORD")
         pOHData(CONST_OH_DEPREC_BUDGET_YEAR) = pOHDataReturn(CONST_OH_DEPREC_BUDGET_YEAR)
         pOHData(CONST_OH_DEPREC_RECEIPT_DATE) = pOHDataReturn(CONST_OH_DEPREC_RECEIPT_DATE)
         pOHData(CONST_OH_DEPREC_ORDER_NO) = pOHDataReturn(CONST_OH_DEPREC_ORDER_NO)
         pOHData(CONST_OH_DEPREC_ASSET_OF_MONTH) = pOHDataReturn(CONST_OH_DEPREC_ASSET_OF_MONTH)

         pOHData(CONST_OH_DEPREC_ECO_LIFE_DOH) = pOHDataReturn(CONST_OH_DEPREC_ECO_LIFE_DOH)
         pOHData(CONST_OH_DEPREC_VALUE) = pOHDataReturn(CONST_OH_DEPREC_VALUE)
         pOHData(CONST_OH_DEPREC_ACCR) = pOHDataReturn(CONST_OH_DEPREC_ACCR)
         pOHData(CONST_OH_ASSET_NET_VALUE) = pOHDataReturn(CONST_OH_ASSET_NET_VALUE)
         pOHData(CONST_OH_DEPREC_DATE) = pOHDataReturn(CONST_OH_DEPREC_DATE)
         pOHData(CONST_OH_DEPREC_DETAIL) = pOHDataReturn(CONST_OH_DEPREC_DETAIL)
         pOHData(CONST_OH_DEPREC_RATE) = pOHDataReturn(CONST_OH_DEPREC_RATE)
         pOHData(CONST_OH_DEPREC_REMARK) = pOHDataReturn(CONST_OH_DEPREC_REMARK)
         mOHArray.Add pOHData()
      Next i
   End If

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function GetData2(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim lngRowCount As Long, lngColCount As Long
Dim i As Long
Dim strprint As String
Dim pCol() As Long
   GetData2 = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_ID", mParam("DOH_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT

   ''' ข้อมูลประวัติการซ่อม
   If Not CallService(gSaSc, "E1_RepEMSR101_2", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data

   If Not SASDShow_Return_Get(gSaSc, rcode, ErrCode) Then
      If ErrCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData2 = True
         GoTo BEFORE_EXIT
      End If
   End If

   lngRowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_2"))
   lngColCount = val(SASDGetValue(gSaSc, rcode, "COL_COUNT_2"))
   If lngRowCount > 0 Then
      ReDim pDataReturn2(0 To lngColCount - 1) As String
      ReDim pData2(0 To CONST_COL_COUNT2 - 1) As String

      sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT_2")
      Rowcount = val(sData)
      Set mArray2 = New CgrdArray
      mArray2.init (CONST_COL_COUNT2)

      For i = 0 To Rowcount - 1
         Call GetData_Record_Array_2(gSaSc, rcode, pDataReturn2, i)
         pData2(CONST_ID) = pDataReturn2(CONST_ID)
         pData2(CONST_IN_REPAIR_DATE) = ThaiDate(pDataReturn2(CONST_IN_REPAIR_DATE))
         pData2(CONST_REPAIR_DESC) = pDataReturn2(CONST_REPAIR_DESC)
         pData2(CONST_SUM_EXPENSE) = pDataReturn2(CONST_SUM_EXPENSE)

         mArray2.Add pData2()
      Next i
   End If
   GetData2 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData2")
   Err.Raise gErrhandler.LastErrNo, "GetData2", gErrhandler.LastErrMsg
End Function

Private Function Operate(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim rcode As Long
Dim strprint As String
Dim strFormat As String
Dim pCol() As Long
Dim mRate As Double
   Operate = False

      If Not GetData(ErrCode) Then Exit Function

'/////////////////////////////////StartDoc//////////////////////////////////////
   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT

      flaglastrec = False
      flaglastrec1 = True
      mcurrentPage = 1
      .StartDoc

      ' ข้อมูลค่าเสื่อมราคา
      Call PrintDetail1

      ' ข้อมูลค่าเสื่อมราคา (ปรับปรุงสภาพ)
      If mOVERHAUL_ORDER_NO > 0 Then
         Call PrintDetailOverhaul
      End If

      ' ข้อมูลประวัติการซ่อม
'      flaglastrec1 = True
'      mcurrentPage = 2
'      .NewPage

'      If Not GetData2(errCode) Then Exit Function
'
'      Call PrintDetail2

      flaglastrec = False
      .TableBorder = tbNone
      .EndDoc
'/////////////////////////////////StartDoc//////////////////////////////////////
   End With

   Call modUtil.PrintOverlayPageNo(mVSP, , mOverleyY)

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintDetail1()
On Error GoTo ErrHandle
Dim i As Long
Dim rcode As Long
Dim strprint As String
Dim strFormat As String
Dim pCol() As Long
Dim mtotal As Double
Dim mLostCost As Double
Dim sDetail As String
Dim sumDeprec As Double
   sDetail = "^8|<10|<19|^6|>8|>9|^5|>8|>9|>9|>9|<!14;"

   With mVSP

      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      'flaglastrec1 = False

      sumDeprec = 0
      .TableBorder = tbAll

      mLostCost = CONST_COST

      If val(CONST_LIFE_DOH) <> 0 Then mLostCost = CONST_COST / val(CONST_LIFE_DOH)

      strprint = ThaiDate(CONST_RECEIPT_DATE) & "|" & CONST_EQ_CON_NO & "|"
      strprint = strprint & CONST_DETAIL & "|" & Format(CONST_QTY, "#,##0") & "|"
      strprint = strprint & Format(CONST_COST, "#,##0.00") & "|" & Format(CONST_EQ_SUM, "#,##0.00") & "|"
      'strprint = strprint & CONST_LIFE_DOH & "|" & Format(mLostCost, "#,##0.00") & "|0.00|0.00|" & Format(CONST_COST, "#,##0.00") & "|;"

      ' 20210727 @suprawat แก้ไขให้คำนวณค่าเสื่อมรายเดือน
      strprint = strprint & CONST_LIFE_DOH & "||||" & Format(CONST_COST, "#,##0.00") & "|;"
      ' 20210727 @suprawat แก้ไขให้คำนวณค่าเสื่อมรายเดือน

      Call .AddTable(sDetail, "", strprint, pCol)
      'ข้อมูลค่าเสื่อมราคา
      If mArray.ItemCount > 0 Then
         For i = 1 To mArray.ItemCount

            mLostCost = CONST_COST / val(mArray(i, CONST_DEPREC_ECO_LIFE_DOH))
            sumDeprec = sumDeprec + CDbl(UnFormat_Number(mArray(i, CONST_DEPREC_ACCR))) + CDbl(UnFormat_Number(mArray(i, CONST_DEPREC_VALUE)))
            'mArray(i, CONST_DEPREC_ACCR) = sumDeprec
            'mtotal = val(CONST_COST) - CDbl(mArray(i, CONST_DEPREC_ACCR))

            'strprint = "30/09/" & mArray(i, CONST_DEPREC_BUDGET_YEAR) & "|" & CONST_EQ_CON_NO & "|"
            'strprint = strprint & CONST_DETAIL & "|" & Format(CONST_QTY, "#,##0") & "|"
            'strprint = strprint & Format(CONST_COST, "#,##0.00") & "|" & Format(CONST_EQ_SUM, "#,##0.00") & "|"
            'strprint = strprint & mArray(i, CONST_DEPREC_ECO_LIFE_DOH) & "|" & Format(mLostCost, "#,##0.00") & "|"
            'strprint = strprint & Format(mArray(i, CONST_DEPREC_VALUE), "#,##0.00") & "|" & Format(val(mArray(i, CONST_DEPREC_ACCR)), "#,##0.00") & "|"
            'strprint = strprint & Format(mtotal, "#,##0.00") & "|;"                   '& "|" & pData(EQ_SUM)

            ' 20210727 @suprawat แก้ไขให้คำนวณค่าเสื่อมรายเดือน
            strprint = ThaiDate(mArray(i, CONST_DEPREC_DATE)) & "||" & mArray(i, CONST_DEPREC_DETAIL) & "|||||"
            If val(mArray(i, CONST_DEPREC_VALUE)) > 0 Then
               strprint = strprint & Format(mArray(i, CONST_DEPREC_RATE), "#,##0.00") & "|"
            Else
               strprint = strprint & "|"
            End If
            strprint = strprint & Format(mArray(i, CONST_DEPREC_VALUE), "#,##0.00") & "|"
            strprint = strprint & Format(val(mArray(i, CONST_DEPREC_ACCR)), "#,##0.00") & "|"

            'strprint = strprint & Format(mtotal, "#,##0.00") & "|;"
            strprint = strprint & Format(mArray(i, CONST_ASSET_NET_VALUE), "#,##0.00") & "|"
            strprint = strprint & mArray(i, CONST_DEPREC_REMARK) & ";"
            ' 20210727 @suprawat แก้ไขให้คำนวณค่าเสื่อมรายเดือน

            Call .AddTable(sDetail, "", strprint, pCol, , , , , , True)
         Next i
      End If
      'flaglastrec1 = True
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail1")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail1", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetailOverhaul()
On Error GoTo ErrHandle
Dim i, j As Long
Dim rcode As Long
Dim strprint As String
Dim strFormat As String
Dim pCol() As Long
Dim mtotal As Double
Dim mLostCost As Double
Dim sDetail As String
Dim sOrderNo, sOldOrderNo As String
Dim sumDeprec As Double

   sDetail = "^8|<10|<19|^6|>8|>9|^5|>8|>9|>9|>9|<!14;"

   With mVSP

      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      'flaglastrec1 = False

      sumDeprec = 0
      .TableBorder = tbAll

      'ข้อมูลค่าเสื่อมราคา (ปรับปรุงสภาพ)
      If mOHArray.ItemCount > 0 Then
         For i = 1 To mOHArray.ItemCount
            CONST_RECEIPT_DATE = mOHArray(i, CONST_OH_DEPREC_RECEIPT_DATE)
            sOldOrderNo = mOHArray(i, CONST_OH_DEPREC_ORDER_NO)
            CONST_LIFE_DOH = mOHArray(i, CONST_OH_DEPREC_ECO_LIFE_DOH)
            CONST_COST = mOHArray(i, CONST_OH_DEPREC_ASSET_OF_MONTH)

            If sOrderNo = "" Or sOrderNo <> sOldOrderNo Then
               sOrderNo = sOldOrderNo

               .NewPage
               strprint = ThaiDate(CONST_RECEIPT_DATE) & "|" & "ปรับปรุงสภาพ ครั้งที่ " & sOrderNo & "|"
               strprint = strprint & CONST_DETAIL & "|" & Format(CONST_QTY, "#,##0") & "|"
               strprint = strprint & Format(CONST_COST, "#,##0.00") & "|" & Format(CONST_COST, "#,##0.00") & "|"
               strprint = strprint & CONST_LIFE_DOH & "||||" & Format(CONST_COST, "#,##0.00") & "|;"

               Call .AddTable(sDetail, "", strprint, pCol)
'GoTo Continue
            End If

            sumDeprec = sumDeprec + CDbl(UnFormat_Number(mOHArray(i, CONST_OH_DEPREC_ACCR))) + CDbl(UnFormat_Number(mOHArray(i, CONST_OH_DEPREC_VALUE)))
            'mOHArray(i, CONST_OH_DEPREC_ACCR) = sumDeprec
            'mtotal = CDbl(mOHArray(i, CONST_OH_DEPREC_ASSET_OF_MONTH)) - CDbl(mOHArray(i, CONST_OH_DEPREC_ACCR))
            strprint = ThaiDate(mOHArray(i, CONST_OH_DEPREC_DATE)) & "||" & mOHArray(i, CONST_OH_DEPREC_DETAIL) & "|||||"
            If val(mOHArray(i, CONST_OH_DEPREC_VALUE)) > 0 Then
               strprint = strprint & Format(mOHArray(i, CONST_OH_DEPREC_RATE), "#,##0.00") & "|"
            Else
               strprint = strprint & "|"
            End If

            strprint = strprint & Format(mOHArray(i, CONST_OH_DEPREC_VALUE), "#,##0.00") & "|"
            strprint = strprint & Format(val(mOHArray(i, CONST_OH_DEPREC_ACCR)), "#,##0.00") & "|"

            'strprint = strprint & Format(mtotal, "#,##0.00") & "|;"
            strprint = strprint & Format(mOHArray(i, CONST_OH_ASSET_NET_VALUE), "#,##0.00") & "|"
            strprint = strprint & mOHArray(i, CONST_OH_DEPREC_REMARK) & ";"

            Call .AddTable(sDetail, "", strprint, pCol, , , , , , True)
CONTINUE:
         Next i
      End If

      'flaglastrec1 = True
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail1")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail1", gErrhandler.LastErrMsg
End Sub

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
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.org_code & "-" & gUser.org_subcode & ")"
   mVSP.currentX = XX
   mVSP.currentY = yy
   mVSP.FontSize = strfontsize
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail2()
On Error GoTo ErrHandle
Dim i As Long
Dim rcode As Long
Dim strprint As String
Dim strFormat As String
Dim Row_index As Long
Dim pCol() As Long

   With mVSP
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE
      .TextAlign = taLeftTop
      .Text = "รหัสหมายเลขเครื่องจักร" & Space$(3) & Format_Machine(mDOH_NO) & vbCrLf

      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      Call PrintHeader2
      If mArray2.ItemCount > 0 Then
         For i = 1 To mArray2.ItemCount
            If i = 1 Then

               Row_index = i

               strprint = Row_index & "|" & mArray2(i, CONST_IN_REPAIR_DATE) & "|" & mArray2(i, CONST_REPAIR_DESC) & "|" & _
                     Format(mArray2(i, CONST_SUM_EXPENSE), "#,##0.00") & "|;"
               Call .AddTable(DETAIL_FORMAT2, "", strprint, pCol, , , , , , True)
               oldRepair_date = mArray2(i, CONST_IN_REPAIR_DATE)
            Else
               If oldRepair_date <> mArray2(i, CONST_IN_REPAIR_DATE) Then
                  Row_index = Row_index + 1
                  strprint = Row_index & "|" & mArray2(i, CONST_IN_REPAIR_DATE) & "|" & mArray2(i, CONST_REPAIR_DESC) & "|" & _
                     Format(mArray2(i, CONST_SUM_EXPENSE), "#,##0.00") & "|;"
                  Call .AddTable(DETAIL_FORMAT2, "", strprint, pCol)
                  oldRepair_date = mArray2(i, CONST_IN_REPAIR_DATE)
               Else
                  strprint = "||" & mArray2(i, CONST_REPAIR_DESC) & "||;"
                  Call .AddTable(DETAIL_FORMAT2, "", strprint, pCol, , , , , , True)
                  oldRepair_date = mArray2(i, CONST_IN_REPAIR_DATE)
               End If
            End If
         Next i
      End If
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail2")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail2", gErrhandler.LastErrMsg
End Sub

Private Sub Print_Head_1()
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim pCol() As Long
   With mVSP
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12
      .FontBold = G_FONTBOLDDETAIL

      .TableBorder = tbNone

      strFormat = "<67|<8|<25;"
      strprint = "|ส่วนราชการ|" & STR_EMS_NAME
      .StartTable
         Call .AddTable(strFormat, "", strprint, pCol)
         Call .TableCell(True, tcFontBold, 1, 3)
      .EndTable

      strFormat = "<67|<9|<24;"
      strprint = "|ศูนย์เครื่องจักรกล|" & CONST_OWNER_ORG_NAME
      .StartTable
         Call .AddTable(strFormat, "", strprint, pCol)
         Call .TableCell(True, tcFontBold, 1, 3)
      .EndTable

      strFormat = "<5|<20|<4|<21|<9|<21|<5|<15;"
      strprint = "ประเภท :|" & CONST_EQ_TYPE_NAME & "|" & "รหัส :|" & Format_DohId(CONST_DOH_NO) & "|" & "ลักษณะ/คุณสมบัติ:|" & CONST_EQ_CAP_NAME & "|" & "รุ่นแบบ :|" & CONST_EQ_MODEL_NAME
      .StartTable
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , True, True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 4)
         Call .TableCell(14, tcFontSize, 1, 4)
         Call .TableCell(True, tcFontBold, 1, 6)
         Call .TableCell(True, tcFontBold, 1, 8)
      .EndTable

      strFormat = "<185|<315|<140|<360;"
      strprint = "สถานที่ตั้ง/ศูนย์เครื่องจักรกลที่รับผิดชอบ :|" & CONST_ORG_NAME & "|" & "ชื่อผู้ขาย / ผู้รับจ้าง / ผู้บริจาค :|" & CONST_SUP_DON_NAME
      .StartTable
         Call .AddTable_MAdj(strFormat, strprint, pCol, "0|0|0|0")
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 4)

      .EndTable

'      strformat = "<7|<18|<7|<18|<15|<35;"
'      strprint = "ประเภทเงิน :|" & CONST_EQ_MONEY_TYPE_NAME & "|วิธีการได้มา : |" & CONST_REF_TYPE_NAME & "|ที่อยู่ผู้ขาย / ผู้รับจ้าง / ผู้บริจาค :|" & CONST_SUP_DON_ADDR & ";"
'      .StartTable
'         Call .AddTable_MAdj(strformat, strprint, pCol, "0|0|0|0|0|0.95")
'         Call .TableCell(True, tcFontBold, 1, 2)
'         Call .TableCell(True, tcFontBold, 1, 4)
'         Call .TableCell(True, tcFontBold, 1, 6)
'      .EndTable

      strFormat = "<7|<43|<15|<35;"
      strprint = "ประเภทเงิน :|" & CONST_EQ_MONEY_TYPE_NAME & "|ที่อยู่ผู้ขาย / ผู้รับจ้าง / ผู้บริจาค :|" & CONST_SUP_DON_ADDR & ";"
      .StartTable
         Call .AddTable_MAdj(strFormat, strprint, pCol, "0|0|0|0.95")
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 4)
         strprint = "วิธีการได้มา : |" & CONST_REF_TYPE_NAME & "||;"
         Call .AddTable_MAdj(strFormat, strprint, pCol, "0|0|0|0.95")
         Call .TableCell(True, tcFontBold, 2, 2)
         Call .TableCell(True, tcFontBold, 2, 4)
         Call .TableCell("2", tcRowSpan, 1, 3, 2, 3)
         Call .TableCell("2", tcRowSpan, 1, 4, 2, 4)
      .EndTable
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Head_1")
   Err.Raise gErrhandler.LastErrNo, "Print_Head_1", gErrhandler.LastErrMsg
End Sub




