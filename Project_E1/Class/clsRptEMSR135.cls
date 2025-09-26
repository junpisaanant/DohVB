VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR135"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR135"
Private Const SCREEN_ID = "EMSR135"
Private Const TITLE_NAME = "ทะเบียนคุมทรัพย์สิน"
Private Const TITLE_NAME2 = "ประวัติการโอนย้ายสังกัดของเครื่องจักรกล"
Private Const STR_EMS_NAME = "กรมทางหลวง"
Private Const C_ORIENTATION = orLandscape
Private Const C_HEAD_FILE_FORMAT As String = "<25|^50|>25;"

Private Const COLUMN_FORMAT  As String = "!^8|^10|^19|^6|^10|^9|^5|^8|^9|^9|^9|^!11;"
Private Const DETAIL_FORMAT  As String = "^8|<10|<19|^6|>10|>9|^5|>8|>9|>9|>9|^!11;"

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
Private CONST_ECO_LIFE_DOH As String
Private CONST_OWNER_ORG_NAME As String

Private CONST_RENT_GROUP_NAME As String
Private CONST_LICENSE_NUM As String
Private CONST_CHASSIS_NUM As String
Private CONST_ENGINE_CUR_NUM As String
Private CONST_DEPREC_TYPE As String

Private CONST_DTL_DOC_DATE As String
Private CONST_DTL_DOC_NO As String
Private CONST_DTL_DEPREC_ACCR As String
Private CONST_DTL_DEPREC_RATE  As String
Private CONST_DTL_TRANS_OLD_ORG_NAME  As String
Private CONST_DTL_TRANS_NEW_ORG_NAME  As String

'''ข้อมูลประวัติการโอนย้ายเครื่องจักรกลข้ามสังกัด
Private Const CONST_TRANS_OWNER_COL_COUNT = 9
Private Const CONST_TRANS_OWNER_DOH_ID = 0
Private Const CONST_TRANS_OWNER_APPR_NO = 1
Private Const CONST_TRANS_OWNER_APPR_DATE = 2
Private Const CONST_TRANS_OWNER_DOC_NO = 3
Private Const CONST_TRANS_OWNER_DOC_DATE = 4
Private Const CONST_TRANS_OWNER_OLD_ORG_FULLCODE = 5
Private Const CONST_TRANS_OWNER_OLD_ORG_NAME = 6
Private Const CONST_TRANS_OWNER_NEW_ORG_FULLCODE = 7
Private Const CONST_TRANS_OWNER_NEW_ORG_NAME = 8

Private mArray As CgrdArray
Private mTransArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mCurY As Double
Private Rowcount As Long
Private pDataReturn() As String
Private pDataReturn2() As String
Private pTransDataReturn() As String
Private pData() As String
Private pData2() As String
Private pTransData() As String
Private mcurrentPage As Long
Private oldRepair_date As String
Private mDOH_NO As String
Private flaglastrec As Boolean
Private flaglastrec1 As Boolean
Private flgsave_pr_Head1 As Boolean

Private mblnPrintHeaderTransfer As Boolean

Private mOverlayY As Double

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

      If Trim$(strDate) = "" Then
         strDate = GetServerUserDate(True)
      End If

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

      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP

      .TextAlign = taCenterTop

      If mcurrentPage = 1 Then
         Call modUtil.PrintHeaderGlobal(mVSP, TITLE_NAME, "", strDate, G_FONTSIZETOP, True)
      Else
         Call modUtil.PrintHeaderGlobal(mVSP, TITLE_NAME2, "", strDate, G_FONTSIZETOP, True)
      End If

      Call Print_Head_1
      If mcurrentPage = 1 Then
         Call PrintHeader
      Else
         Call PrintHeaderTransfer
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

   If Not mblnPrintHeader Then Exit Sub

   mCurY = mVSP.currentY
   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = 12 'G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbColumns

   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   sTableHead = "วัน เดือน ปี|ที่เอกสาร|รายการ|จำนวน|ราคาต่อ|มูลค่ารวม|อายุ|อัตราค่าเสื่อม|ค่าเสื่อมราคา|ค่าเสื่อมราคา|มูลค่าสุทธิ|หมายเหตุ;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)

   sTableHead = "|||หน่วย|หน่วย / ชุด||ใช้งาน|ราคา|ประจำปี|สะสม||;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)

   sTableHead = "||||/ กลุ่ม|||" & "(ราย" & CONST_DEPREC_TYPE & ")|" & "   |||;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   
   mVSP.DrawLine mVSP.MarginLeft, mCurY, mVSP.MarginLeft, mVSP.currentY
   Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, 12)
   Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, mVSP.currentY, mCurY)
   mVSP.TableBorder = tbNone

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTransfer()
On Error GoTo ErrHandle

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim COLUMN_TRANS_FORMAT As String

   COLUMN_TRANS_FORMAT = "^3|^5|^8|^15|^15;"

   If Not mblnPrintHeaderTransfer Then Exit Sub
   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   mCurY = mVSP.currentY
   mVSP.FontName = G_SRH_FONTNAMEHEADER
   mVSP.FontSize = G_SRH_FONTSIZEHEADER - 1
   mVSP.FontBold = G_SRH_FONTBOLDHEADER

   sTableHead = "ลำดับที่|วัน เดือน ปี โอนย้าย| เลขที่เอกสาร โอนย้าย" & vbCrLf & "(พ. 1-26)|ศูนย์เครื่องจักรกลต้นสังกัด|ศูนย์เครื่องจักรกลที่รับโอน;"
   Call mVSP.AddTable(COLUMN_TRANS_FORMAT, "", sTableHead, pCol())

   mVSP.DrawLine mVSP.MarginLeft, mCurY, mVSP.MarginLeft, mVSP.currentY
   Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_TRANS_FORMAT, 1, 5)
   Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_TRANS_FORMAT, 1, mVSP.currentY, mCurY)
   mVSP.TableBorder = tbNone

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTransfer")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTransfer", gErrhandler.LastErrMsg
End Sub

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
      
      ' ประวัติการโอนย้ายสังกัดของเครื่องจักรกล
      If mTransArray.ItemCount > 0 Then
         mcurrentPage = 2
         mblnPrintHeaderTransfer = True
         .NewPage

         Call PrintDetailTransfer
      End If

      flaglastrec = False
      .TableBorder = tbNone
      .EndDoc
'/////////////////////////////////StartDoc//////////////////////////////////////
   End With

   Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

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

   If Not CallService(gSaSc, "E1_RepEMSR135", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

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
   CONST_OWNER_ORG_NAME = SASDGetValue(gSaSc, rcode, "OWNER_ORG_NAME")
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
   CONST_ECO_LIFE_DOH = SASDGetValue(gSaSc, rcode, "ECO_LIFE_DOH")

   CONST_RENT_GROUP_NAME = SASDGetValue(gSaSc, rcode, "RENT_GROUP_NAME")
   CONST_LICENSE_NUM = SASDGetValue(gSaSc, rcode, "LICENSE_NUM")
   CONST_CHASSIS_NUM = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
   CONST_ENGINE_CUR_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_CUR_NUM")
   CONST_DEPREC_TYPE = SASDGetValue(gSaSc, rcode, "DEPREC_TYPE")

   CONST_DTL_DOC_DATE = SASDGetValue(gSaSc, rcode, "DTL_DOC_DATE")
   CONST_DTL_DOC_NO = SASDGetValue(gSaSc, rcode, "DTL_DOC_NO")
   CONST_DTL_DEPREC_ACCR = SASDGetValue(gSaSc, rcode, "DTL_DEPREC_ACCR")
   CONST_DTL_DEPREC_RATE = SASDGetValue(gSaSc, rcode, "DTL_DEPREC_RATE")
   CONST_DTL_TRANS_OLD_ORG_NAME = SASDGetValue(gSaSc, rcode, "DTL_TRANS_OLD_ORG_NAME")
   CONST_DTL_TRANS_NEW_ORG_NAME = SASDGetValue(gSaSc, rcode, "DTL_TRANS_NEW_ORG_NAME")

   CONST_DETAIL = CONST_RENT_GROUP_NAME & vbCrLf & _
                  "ยี่ห้อ " & CONST_EQ_MAKE_NAME & vbCrLf & _
                  "หมายเลขทะเบียนรถ " & CONST_LICENSE_NUM & vbCrLf & _
                  "หมายเลขตัวรถ " & CONST_CHASSIS_NUM & vbCrLf & _
                  "หมายเลขเครื่องยนต์ " & CONST_ENGINE_CUR_NUM

   If CONST_DTL_TRANS_OLD_ORG_NAME <> "" And CONST_DTL_TRANS_NEW_ORG_NAME <> "" Then
      CONST_DETAIL = CONST_DETAIL & vbCrLf & _
                        "ต้นสังกัดเดิม " & CONST_DTL_TRANS_OLD_ORG_NAME & vbCrLf & _
                        "ต้นสังกัดใหม่ " & CONST_DTL_TRANS_NEW_ORG_NAME
   End If

   lngRowCount = val(SASDGetValue(gSaSc, rcode, "TRANS_OWNER_ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, rcode, "TRANS_OWNER_COL_COUNT"))
   If lngRowCount > 0 Then
      ReDim pTransDataReturn(0 To lngColCount - 1) As String
      ReDim pTransData(0 To CONST_TRANS_OWNER_COL_COUNT - 1) As String

      sData = gSaSc.SASDGetValue(rcode, "TRANS_OWNER_ROW_COUNT")
      Rowcount = val(sData)
      Set mTransArray = New CgrdArray
      mTransArray.init (CONST_TRANS_OWNER_COL_COUNT)
      For i = 0 To Rowcount - 1
         Call GetData_Record_Array(gSaSc, rcode, pTransDataReturn, i, "TRANS_OWNER_RECORD")
         pTransData(CONST_TRANS_OWNER_DOH_ID) = pTransDataReturn(CONST_TRANS_OWNER_DOH_ID)
         pTransData(CONST_TRANS_OWNER_APPR_NO) = pTransDataReturn(CONST_TRANS_OWNER_APPR_NO)
         pTransData(CONST_TRANS_OWNER_APPR_DATE) = pTransDataReturn(CONST_TRANS_OWNER_APPR_DATE)
         pTransData(CONST_TRANS_OWNER_DOC_NO) = pTransDataReturn(CONST_TRANS_OWNER_DOC_NO)
         pTransData(CONST_TRANS_OWNER_DOC_DATE) = pTransDataReturn(CONST_TRANS_OWNER_DOC_DATE)
         pTransData(CONST_TRANS_OWNER_OLD_ORG_FULLCODE) = pTransDataReturn(CONST_TRANS_OWNER_OLD_ORG_FULLCODE)
         pTransData(CONST_TRANS_OWNER_OLD_ORG_NAME) = pTransDataReturn(CONST_TRANS_OWNER_OLD_ORG_NAME)
         pTransData(CONST_TRANS_OWNER_NEW_ORG_FULLCODE) = pTransDataReturn(CONST_TRANS_OWNER_NEW_ORG_FULLCODE)
         pTransData(CONST_TRANS_OWNER_NEW_ORG_NAME) = pTransDataReturn(CONST_TRANS_OWNER_NEW_ORG_NAME)
         mTransArray.Add pTransData()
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

Private Sub PrintDetail1()
On Error GoTo ErrHandle
Dim i As Long
Dim rcode As Long
Dim strprint As String
Dim strFormat As String
Dim pCol() As Long
Dim mtotal As Double
Dim mLostCost As Double
   With mVSP

      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      flaglastrec1 = False

      .TableBorder = tbAll
      mLostCost = CONST_COST
      If val(CONST_ECO_LIFE_DOH) <> 0 Then mLostCost = CONST_COST / val(CONST_ECO_LIFE_DOH)
      mtotal = val(CONST_EQ_SUM) - val(CONST_DTL_DEPREC_ACCR)

'      If CONST_DTL_DOC_NO <> "" Then
'         strprint = ThaiDate(CONST_DTL_DOC_DATE) & "|" & CONST_DTL_DOC_NO & "|"
'         strprint = strprint & CONST_DETAIL & "|" & Format(CONST_QTY, "#,##0") & "|"
'         strprint = strprint & Format(CONST_COST, "#,##0.00") & "|" & Format(CONST_EQ_SUM, "#,##0.00") & "|"
'         strprint = strprint & CONST_ECO_LIFE_DOH & "|" & Format(mLostCost, "#,##0.00") & "|0.00|" & Format(CONST_DTL_DEPREC_ACCR, "#,##0.00") & "|" & Format(mtotal, "#,##0.00") & "|;"
'      Else
'         strprint = ThaiDate(CONST_RECEIPT_DATE) & "|" & CONST_EQ_CON_NO & "|"
'         strprint = strprint & CONST_DETAIL & "|" & Format(CONST_QTY, "#,##0") & "|"
'         strprint = strprint & Format(CONST_COST, "#,##0.00") & "|" & Format(CONST_EQ_SUM, "#,##0.00") & "|"
'         strprint = strprint & CONST_ECO_LIFE_DOH & "|" & Format(mLostCost, "#,##0.00") & "|0.00|" & Format(CONST_DTL_DEPREC_ACCR, "#,##0.00")  & "|" & Format(mtotal, "#,##0.00") & "|;"
'      End If

      ' 20210727 @suprawat แก้ไขให้คำนวณค่าเสื่อมรายเดือน
      If CONST_DTL_DOC_NO <> "" Then
         strprint = ThaiDate(CONST_DTL_DOC_DATE) & "|" & CONST_DTL_DOC_NO & "|"
         strprint = strprint & CONST_DETAIL & "|" & Format(CONST_QTY, "#,##0") & "|"
         strprint = strprint & Format(CONST_COST, "#,##0.00") & "|" & Format(CONST_EQ_SUM, "#,##0.00") & "|"
         strprint = strprint & CONST_ECO_LIFE_DOH & "|" & Format(CONST_DTL_DEPREC_RATE, "#,##0.00") & "|0.00|" & Format(CONST_DTL_DEPREC_ACCR, "#,##0.00") & "|" & Format(mtotal, "#,##0.00") & "|;"
      Else
         strprint = ThaiDate(CONST_RECEIPT_DATE) & "|" & CONST_EQ_CON_NO & "|"
         strprint = strprint & CONST_DETAIL & "|" & Format(CONST_QTY, "#,##0") & "|"
         strprint = strprint & Format(CONST_COST, "#,##0.00") & "|" & Format(CONST_EQ_SUM, "#,##0.00") & "|"
         strprint = strprint & CONST_ECO_LIFE_DOH & "|" & Format(CONST_DTL_DEPREC_RATE, "#,##0.00") & "|0.00|" & Format(CONST_DTL_DEPREC_ACCR, "#,##0.00") & "|" & Format(mtotal, "#,##0.00") & "|;"
      End If
      ' 20210727 @suprawat แก้ไขให้คำนวณค่าเสื่อมรายเดือน

      Call .AddTable(DETAIL_FORMAT, "", strprint, pCol, , , , , , True)
      flaglastrec1 = True

   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail1")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail1", gErrhandler.LastErrMsg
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

Private Sub PrintDetailTransfer()
On Error GoTo ErrHandle
Dim i, j As Long
Dim rcode As Long
Dim strprint As String
Dim pCol() As Long
Dim DETAIL_TRANS_FORMAT As String

   DETAIL_TRANS_FORMAT = "^3|^5|<8|<15|<15;"

   With mVSP

      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL

      .TableBorder = tbAll

      '''ข้อมูลประวัติการโอนย้ายเครื่องจักรกลข้ามสังกัด
      If mTransArray.ItemCount > 0 Then
         For i = 1 To mTransArray.ItemCount
            strprint = i & "|"
            strprint = strprint & ThaiDate(mTransArray(i, CONST_TRANS_OWNER_DOC_DATE)) & "|"
            strprint = strprint & mTransArray(i, CONST_TRANS_OWNER_DOC_NO) & "|"
            strprint = strprint & mTransArray(i, CONST_TRANS_OWNER_OLD_ORG_NAME) & "|"
            strprint = strprint & mTransArray(i, CONST_TRANS_OWNER_NEW_ORG_NAME) & "|;"

            Call .AddTable(DETAIL_TRANS_FORMAT, "", strprint, pCol, , , , , , True)
         Next i
      End If
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail1")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail1", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   mblnPrintHeader = True
   mblnNewPage = True
   mblnBfooter = True
   mblnPrintHeaderTransfer = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Set mArray = Nothing
'   Set mArray2 = Nothing
   Set mTransArray = Nothing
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
'   Set mArray2 = New CgrdArray
   Set mTransArray = New CgrdArray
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

