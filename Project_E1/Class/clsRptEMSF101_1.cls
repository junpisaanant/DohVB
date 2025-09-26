VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF101_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSF101_1"
Private Const SCREEN_ID = "EMSF101"
Private Const TITLE_NAME = "แบบ พ.4-04"
Private Const TITLE_NAME1 = "กรมธรรม์ภาคบังคับ"
Private Const TITLE_NAME2 = "รายละเอียดเครื่องจักร / ยานพาหนะ"
Private Const TITLE_NAME3 = "กรมธรรม์ภาคสมัครใจ"
Private Const C_ORIENTATION = orPortrait

Private Const INCRESS_FONT_SIZE As Long = 1

Private Const CONST_FONTSIZEDETAIL = 13

Private Const CONST_EQ_DOH_NO = 0
Private Const CONST_EQ_CON_NO = 1
Private Const CONST_EQ_TYPE_CODE = 2
Private Const CONST_EQ_TYPE_NAME = 3
Private Const CONST_SP_ID = 4
Private Const CONST_ECO_LIFE_MOF = 5
Private Const CONST_LICENSE_NUM = 6
Private Const CONST_EQ_MAKE_CODE = 7
Private Const CONST_EQ_MAKE_NAME = 8
Private Const CONST_EQ_MODEL_CODE = 9
Private Const CONST_EQ_MODEL_NAME = 10
Private Const CONST_COLOR = 11
Private Const CONST_COST = 12
Private Const CONST_PART_REQUEST_NO = 13
Private Const CONST_EQ_CAP_CODE = 14
Private Const CONST_EQ_CAP_NAME = 15
Private Const CONST_LICENSE_DATE = 16
Private Const CONST_RECEIPT_DATE = 17
Private Const CONST_EQ_MONEY_TYPE_NAME = 18
Private Const CONST_REF_TYPE_NAME = 19
Private Const CONST_WARRANTY_EFF_DATE = 20
Private Const CONST_WARRANTY_EXP_DATE = 21
Private Const CONST_WARRANTY_METER = 22
Private Const CONST_RENT_ORG_CODE = 23
Private Const CONST_RENT_ORG_NAME = 24
Private Const CONST_CHASSIS_NUM = 25
Private Const CONST_CHASSIS_POS = 26
Private Const CONST_ENGINE_CUR_NUM = 27
Private Const CONST_ENGINE_POS = 28
Private Const CONST_IMAGE_ID = 29
Private Const CONST_IMAGE_TYPE = 30
Private Const CONST_DIM_WIDTH = 31
Private Const CONST_DIM_LENGTH = 32
Private Const CONST_DIM_HEIGHT = 33
Private Const CONST_WEIGHT = 34
Private Const CONST_PLAY_LOAD = 35
Private Const CONST_GROSS_WT = 36
Private Const CONST_MFG_YEAR = 37
Private Const CONST_PC_COUNTRY = 38
Private Const CONST_SUP_DON_NAME = 39
Private Const CONST_DEALER_NAME = 40
Private Const CONST_EQ_CON_ID = 41
Private Const CONST_ECO_LIFE_IN = 42
Private Const CONST_DOC_DATE = 43
Private Const CONST_PRV_NAME = 44
Private Const CONST_PART_REQUEST_DATE = 45
Private Const CONST_SIGN_CREATE_NAME = 46
Private Const CONST_SIGN_CREATE_POS = 47
Private Const CONST_SIGN_VERIFY_NAME = 48
Private Const CONST_SIGN_VERIFY_POS = 49

Private Const CONST_INSUR_LAW_NO = 50
Private Const CONST_INSUR_LAW_PRICE_NAME = 51
Private Const CONST_INSUR_LAW_COP_NAME = 52
Private Const CONST_INSUR_LAW_EFF_DATE = 53
Private Const CONST_INSUR_LAW_EXP_DATE = 54
Private Const CONST_INSUR_LAW_PRICE = 55

Private Const CONST_INSUR_CLS_TYPE = 56
Private Const CONST_INSUR_CLS_NO = 57
Private Const CONST_INSUR_CLS_PRICE_NAME = 58
Private Const CONST_INSUR_CLS_COP_NAME = 59
Private Const CONST_INSUR_CLS_EFF_DATE = 60
Private Const CONST_INSUR_CLS_EXP_DATE = 61
Private Const CONST_INSUR_CLS_PRICE = 62

Private Const CONST_OWNER_ORG_CODE = 63
Private Const CONST_OWNER_ORG_NAME = 64

Private Const CONST_REMARK = 65

Private Const CONST_COL_COUNT = 66


Private mBorderWidth  As Double
Private mBorderHeight As Double
Private mCgrdArray As CgrdArray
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
Private Image_pic As Image
Private mPic_width As String
Private mPic_height As String
Dim RowCount As Long
Dim rcode As Long
Dim pData() As String
Dim strprint As String
Dim pDataReturn() As String
Dim mStartYHeader As Double
Dim mLastYofPage As Double
Dim yyResult As String
Dim mmResult As String
Dim page1 As Boolean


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
   Set mCgrdArray = Nothing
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
   
'   Set mcgrdArray = RHS
'   mcgrdArray.Init (CONST_COL_COUNT)
   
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

   
'   Set mcgrdArray = New CgrdArray
   
   If Not GetData(Errcode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
   Call PrintDetail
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

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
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
      
      
      ' ======= Default Report Head  ================
      
'      .TableBorder = tbNone
      
      
      ' ROW 1
      
      .TextAlign = taRightTop
      .FontName = G_FONTNAMEDETAIL
      .FontSize = CONST_FONTSIZEDETAIL + INCRESS_FONT_SIZE
      .FontBold = G_FONTBOLDDETAIL
      
      If page1 Then
         .Text = TITLE_NAME & vbCrLf
      Else
         .Text = "" & vbCrLf
      End If
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub




Private Function GetData(Errcode As Long) As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim i As Long
   GetData = False


   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", mParam("DOH_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'   rcode = gSASc.CallService("E1_GetEquip", pSASD, 360)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquip" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

'   Output Data
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   pData(CONST_EQ_CON_ID) = SASDGetValue(gSaSc, rcode, "EQ_CON_ID")
   pData(CONST_EQ_DOH_NO) = SASDGetValue(gSaSc, rcode, "EQ_DOH_NO")  'รหัสกรม
   pData(CONST_EQ_CON_NO) = SASDGetValue(gSaSc, rcode, "EQ_CON_NO")  'เลขที่สัญญา
   pData(CONST_EQ_TYPE_CODE) = SASDGetValue(gSaSc, rcode, "EQ_TYPE_CODE")    ' รหัสเครื่องจักร
   pData(CONST_EQ_TYPE_NAME) = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")  ' ชื่อเครื่องจักร
   pData(CONST_SP_ID) = SASDGetValue(gSaSc, rcode, "SP_ID")  ' ประเภทมิเตอร์
   pData(CONST_ECO_LIFE_MOF) = SASDGetValue(gSaSc, rcode, "ECO_LIFE_MOF")  'อายุใช้งาน
   pData(CONST_LICENSE_NUM) = SASDGetValue(gSaSc, rcode, "LICENSE_NUM") ' หมายเลขทะเบียนเครื่องจักร
   pData(CONST_EQ_MAKE_CODE) = SASDGetValue(gSaSc, rcode, "EQ_MAKE_CODE")      ' รหัสยี่ห้อเครื่องจักร
   pData(CONST_EQ_MAKE_NAME) = SASDGetValue(gSaSc, rcode, "EQ_MAKE_NAME")    ' ชื่อยี่ห้อเครื่องจักร
   pData(CONST_EQ_MODEL_CODE) = SASDGetValue(gSaSc, rcode, "EQ_MODEL_CODE")     ' รหัสรุ่นเครื่องจักร
   pData(CONST_EQ_MODEL_NAME) = SASDGetValue(gSaSc, rcode, "EQ_MODEL_NAME")   ' ชื่อรุ่นเครื่องจักร
   pData(CONST_COLOR) = SASDGetValue(gSaSc, rcode, "COLOR") 'สี
   pData(CONST_EQ_CAP_CODE) = SASDGetValue(gSaSc, rcode, "EQ_CAP_CODE")       ' รหัสสมรรถนะ
   pData(CONST_EQ_CAP_NAME) = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")     ' ชื่อสมรรถนะเครื่องจักร
   pData(CONST_PART_REQUEST_NO) = SASDGetValue(gSaSc, rcode, "PART_REQUEST_NO") ' เลขที่ใบเบิก
   pData(CONST_PART_REQUEST_DATE) = ThaiDate(SASDGetValue(gSaSc, rcode, "PART_REQUEST_DATE"))   ' วันที่ใบเบิก
   pData(CONST_LICENSE_DATE) = ThaiDate(SASDGetValue(gSaSc, rcode, "LICENSE_DATE"))   ' วันที่จดทะเบียน
   pData(CONST_RECEIPT_DATE) = ThaiDate(SASDGetValue(gSaSc, rcode, "RECEIPT_DATE")) 'วันตรวจรับ
   pData(CONST_EQ_MONEY_TYPE_NAME) = (SASDGetValue(gSaSc, rcode, "EQ_MONEY_TYPE_NAME")) 'ชื่อประเภทเงิน
   pData(CONST_REF_TYPE_NAME) = SASDGetValue(gSaSc, rcode, "REF_TYPE_NAME") ' ชื่ออ้างอิงของประเภทเงิน
   pData(CONST_WARRANTY_EFF_DATE) = ThaiDate(SASDGetValue(gSaSc, rcode, "WARRANTY_EFF_DATE"))   ' วันที่เริ่มการรับประกัน
   pData(CONST_WARRANTY_EXP_DATE) = ThaiDate(SASDGetValue(gSaSc, rcode, "WARRANTY_EXP_DATE"))   ' วันที่สิ้นสุดการรับประกัน
   pData(CONST_WARRANTY_METER) = ThaiDate(SASDGetValue(gSaSc, rcode, "WARRANTY_METER"))   ' วันที่สิ้นสุดการรับประกันมิเตอร์
   pData(CONST_RENT_ORG_CODE) = Format_Org(SASDGetValue(gSaSc, rcode, "RENT_ORG_CODE"))
   pData(CONST_RENT_ORG_NAME) = SASDGetValue(gSaSc, rcode, "RENT_ORG_NAME") ' ชื่อหน่วยงานผู้ควบคุม
   pData(CONST_OWNER_ORG_CODE) = Format_Org(SASDGetValue(gSaSc, rcode, "OWNER_ORG_CODE"))
   pData(CONST_OWNER_ORG_NAME) = SASDGetValue(gSaSc, rcode, "OWNER_ORG_NAME")
   pData(CONST_REMARK) = SASDGetValue(gSaSc, rcode, "REMARK")
      
   pData(CONST_CHASSIS_NUM) = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM") ' หมายเลขตัวรถ
   pData(CONST_CHASSIS_POS) = SASDGetValue(gSaSc, rcode, "CHASSIS_POS") ' ตำแหน่งหมายเลขตัวรถ
   pData(CONST_ENGINE_CUR_NUM) = SASDGetValue(gSaSc, rcode, "ENGINE_CUR_NUM") ' หมายเลขเครื่องยนต์ที่จดทะเบียน
   pData(CONST_ENGINE_POS) = SASDGetValue(gSaSc, rcode, "ENGINE_POS") ' ตำแหน่งหมายเลขเครื่องยนต์
   pData(CONST_IMAGE_ID) = gSaSc.SASDGetValue(rcode, "IMAGE_ID")
   pData(CONST_IMAGE_TYPE) = gSaSc.SASDGetValue(rcode, "IMAGE_TYPE")
   pData(CONST_MFG_YEAR) = SASDGetValue(gSaSc, rcode, "MFG_YEAR") ' ปีค.ศ.ที่ผลิต
   pData(CONST_PC_COUNTRY) = SASDGetValue(gSaSc, rcode, "PC_COUNTRY")   ' ประเทศที่ผลิต
   pData(CONST_DIM_WIDTH) = Format_Number(SASDGetValue(gSaSc, rcode, "DIM_WIDTH"), 0, True)    '   ขนาดตัวเครื่องจักร กว้าง
   pData(CONST_DIM_LENGTH) = Format_Number(SASDGetValue(gSaSc, rcode, "DIM_LENGTH"), 0, True) '  ขนาดตัวเครื่องจักร ยาว
   pData(CONST_DIM_HEIGHT) = Format_Number(SASDGetValue(gSaSc, rcode, "DIM_HEIGHT"), 0, True) '  ขนาดตัวเครื่องจักร สูง
   pData(CONST_WEIGHT) = Format_Number(SASDGetValue(gSaSc, rcode, "WEIGHT"), 0, True) '   น้ำหนักเครื่องจักร (กก.)
   pData(CONST_PLAY_LOAD) = Format_Number(SASDGetValue(gSaSc, rcode, "PLAY_LOAD"), 0, True)      '   น้ำหนักบรรทุก (กก.)
   pData(CONST_GROSS_WT) = Format_Number(SASDGetValue(gSaSc, rcode, "GROSS_WT"), 0, True) ' น้ำหนักรวม (กก.)
   pData(CONST_SUP_DON_NAME) = SASDGetValue(gSaSc, rcode, "SUP_DON_NAME")  ' ชื่อผู้ขาย / บริจาค
   pData(CONST_DEALER_NAME) = SASDGetValue(gSaSc, rcode, "DEALER_NAME")  ' ชื่อตัวแทนจำหน่าย
   pData(CONST_COST) = SASDGetValue(gSaSc, rcode, "COST")
   pData(CONST_ECO_LIFE_IN) = SASDGetValue(gSaSc, rcode, "ECO_LIFE_IN")
   pData(CONST_DOC_DATE) = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   pData(CONST_PRV_NAME) = SASDGetValue(gSaSc, rcode, "PRV_NAME")
   

   pData(CONST_SIGN_CREATE_NAME) = SASDGetValue(gSaSc, rcode, "SIGN_CREATE_NAME")
   pData(CONST_SIGN_CREATE_POS) = SASDGetValue(gSaSc, rcode, "SIGN_CREATE_POS")
   pData(CONST_SIGN_VERIFY_NAME) = SASDGetValue(gSaSc, rcode, "SIGN_VERIFY_NAME")
   pData(CONST_SIGN_VERIFY_POS) = SASDGetValue(gSaSc, rcode, "SIGN_VERIFY_POS")
   
   pData(CONST_INSUR_LAW_NO) = SASDGetValue(gSaSc, rcode, "INSUR_LAW_NO")
   pData(CONST_INSUR_LAW_PRICE_NAME) = SASDGetValue(gSaSc, rcode, "INSUR_LAW_PRICE_NAME")
   pData(CONST_INSUR_LAW_COP_NAME) = SASDGetValue(gSaSc, rcode, "INSUR_LAW_COP_NAME")
   pData(CONST_INSUR_LAW_EFF_DATE) = ThaiDate(SASDGetValue(gSaSc, rcode, "INSUR_LAW_EFF_DATE"))
   pData(CONST_INSUR_LAW_EXP_DATE) = ThaiDate(SASDGetValue(gSaSc, rcode, "INSUR_LAW_EXP_DATE"))
   pData(CONST_INSUR_LAW_PRICE) = Format_Number(SASDGetValue(gSaSc, rcode, "INSUR_LAW_PRICE"))
   
   pData(CONST_INSUR_CLS_TYPE) = SASDGetValue(gSaSc, rcode, "INSUR_CLS_TYPE")
   pData(CONST_INSUR_CLS_NO) = SASDGetValue(gSaSc, rcode, "INSUR_CLS_NO")
   pData(CONST_INSUR_CLS_PRICE_NAME) = SASDGetValue(gSaSc, rcode, "INSUR_CLS_PRICE_NAME")
   pData(CONST_INSUR_CLS_COP_NAME) = SASDGetValue(gSaSc, rcode, "INSUR_CLS_COP_NAME")
   pData(CONST_INSUR_CLS_EFF_DATE) = ThaiDate(SASDGetValue(gSaSc, rcode, "INSUR_CLS_EFF_DATE"))
   pData(CONST_INSUR_CLS_EXP_DATE) = ThaiDate(SASDGetValue(gSaSc, rcode, "INSUR_CLS_EXP_DATE"))
   pData(CONST_INSUR_CLS_PRICE) = Format_Number(SASDGetValue(gSaSc, rcode, "INSUR_CLS_PRICE"))
   
   If pData(CONST_INSUR_CLS_NO) = "" Then pData(CONST_INSUR_CLS_TYPE) = "-"
   For i = CONST_INSUR_LAW_NO To CONST_COL_COUNT - 1
      If pData(i) = "" Then pData(i) = "-"
   Next

   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub PrintDetail()
On Error GoTo ErrHandle
Dim pic As IPictureDisp
Dim i As Long
Dim strprint As String
Dim pCol() As Long
Dim Errcode As Long
Dim strFormat As String
Dim strFormat2 As String
Dim strFormat3 As String
Dim strFormat4 As String
Dim strtype As String
Dim curY As Double
Dim CurY2 As Double
Dim curY_ver As Double
Dim shiftY As Double
Dim picPosTopY As Double
Dim picPosBottomY As Double
         
     With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = 400
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      

      mBorderWidth = .PageWidth - .MarginLeft - .MarginRight
      mBorderHeight = 3800
      
      m_PWidth = mVSP.PageWidth
      m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
      
      page1 = True
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      '.FontSize = G_FONTSIZEDETAIL
      .FontSize = 22 + INCRESS_FONT_SIZE
      .FontBold = True
      '.LineSpacing = 115
      'row 1
      .TableBorder = tbBoxRows
      strFormat = "^100 ;"
      Call .AddTable(strFormat, "", TITLE_NAME2 & "|", pCol)
            
      'row 2
      .FontName = G_FONTNAMEDETAIL
      .FontSize = CONST_FONTSIZEDETAIL + INCRESS_FONT_SIZE
      .FontBold = G_FONTBOLDDETAIL
      CurY2 = .currentY
      strFormat2 = "<25|75;"
      strprint = "ประเภทเครื่องจักร/ยานพาหนะ :|" & pData(CONST_EQ_TYPE_NAME) & ";"
      
      'Call .AddTable(strFormat2, "", strPrint, pCol)
      .StartTable
         Call .AddTable(strFormat2, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable

      'row 3
      strFormat = "<55|<45;"
      .TableBorder = tbBoxRows
      curY = .currentY
      strprint = "หมายเลขรหัสกรมทางหลวง (Highway department registration No.) :| " & frmEMSS102.mskDoh_id.Text & ";"

      .StartTable
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(taLeftMiddle, tcAlign, 1, 1)
         Call .TableCell(22, tcFontSize, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable
      
      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat, 3, CurY2, .currentY)
      'row 4
      curY = .currentY
      strFormat = "<50|<50;"
      strprint = "หมายเลขทะเบียนกรมการขนส่งทางบก (Public registration No.) :| " & pData(CONST_LICENSE_NUM) & "  " & pData(CONST_PRV_NAME) & ";"
      
      .StartTable
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(taLeftMiddle, tcAlign, 1, 1)
         Call .TableCell(22, tcFontSize, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable
      
      '.TableBorder = tbAll
      curY_ver = .currentY
      strFormat2 = "<29.5|<20.5|<31|<19;"
      strprint = "อายุมาตรฐานการใช้งานกรมทางหลวง :|" & pData(CONST_ECO_LIFE_IN) & " ปี|อายุมาตรฐานการใช้งานกรมบัญชีกลาง :|" & pData(CONST_ECO_LIFE_MOF) & " ปี;"
      'Call .AddTable(strFormat2, "", strPrint, pCol, , , , , , , , , True)
      .StartTable
         Call .AddTable(strFormat2, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 4)
      .EndTable
      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat2, 3, curY_ver, .currentY)
      
      '.TableBorder = tbAll
      'row 5
      curY_ver = .currentY
      'strFormat3 = "<11.5|<23.5|<15.5|<25.5|<9.5|<14.5 ;"
      strFormat3 = "<11.5|<18.5|<15.5|<35.5|<9.5|<9.5 ;"
      
      strprint = "ยี่ห้อ (Make) :|" & pData(CONST_EQ_MAKE_NAME) & "|" & "รุ่น/แบบ (Model) :|" & pData(CONST_EQ_MODEL_NAME) & "|สี (Color) :|" & pData(CONST_COLOR) & ";"
      'Call .AddTable(strFormat3, "", strPrint, pCol)
      .StartTable
         'Call .AddTable(strFormat3, "", strprint, pCol, , , , , , , , ,  True, "0|0.5|0|2|0|0.5|;")
         Call .AddTable_MAdj(strFormat3, strprint, pCol, "0|0|0|0.85|0|0|;")
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 4)
         Call .TableCell(True, tcFontBold, 1, 6)
      .EndTable
      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat3, 3, curY_ver, .currentY)
      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat3, 5, curY_ver, .currentY)
      
      'row 6
      strFormat = "<19|<81;"
      strprint = "สมรรถนะ (Capacity) :|" & pData(CONST_EQ_CAP_NAME) & ";"
      'Call .AddTable(strFormat, "", strPrint, pCol)
       .StartTable
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable
      
      'row 7
      strFormat = "<26|<74;"
      strprint = "หลักฐานการได้มา (Reference) :|" & "สัญญาเลขที่ " & pData(CONST_EQ_CON_NO) & "    ลงวันที่ " & pData(CONST_DOC_DATE) & "|"
      'Call .AddTable(strFormat, "", strPrint, pCol)
      .StartTable
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable
      
      'row 8
      curY_ver = .currentY
      .TableBorder = tbBox
      If pData(CONST_DEALER_NAME) <> "" Then
         strFormat = "<15.5|<20|<21.5|<43;"
         strprint = "ตัวแทนจำหน่าย (Dealer) :|" & pData(CONST_DEALER_NAME)
      ElseIf pData(CONST_SUP_DON_NAME) <> "" Then
         strFormat = "<15.5|<20|<13|<51.5 ;"
         strprint = "ผู้ขาย/บริจาค :|" & pData(CONST_SUP_DON_NAME)
      Else
         strFormat = "<15.5|<20|<21.5|<43;"
         strprint = "ตัวแทนจำหน่าย (Dealer) :|" & ""
      End If
      
      strprint = "ราคาเครื่องจักรกล :|" & Format_Number(pData(CONST_COST)) & " บาท|" & strprint
      'Call .AddTable(strFormat, "", strPrint, pCol)
      .StartTable
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 4)
      .EndTable
      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat, 3, curY_ver, .currentY)
      
      'row 9
      curY_ver = .currentY
      strFormat2 = "<11|<39|<11|<39;"
      strprint = "ประเภทเงิน :|" & pData(CONST_EQ_MONEY_TYPE_NAME) & "|" & "วิธีการได้มา :|" & pData(CONST_REF_TYPE_NAME)
      'Call .AddTable(strFormat2, "", strPrint, pCol)
      .StartTable
         Call .AddTable(strFormat2, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 4)
      .EndTable
      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat2, 3, curY_ver, .currentY)
       
      'row 10
      curY_ver = .currentY
      strFormat2 = "<11|<49|<25|<15;"
      strprint = "ใบเบิกเลขที่ :|" & pData(CONST_PART_REQUEST_NO) & "    ลงวันที่ " & pData(CONST_PART_REQUEST_DATE) & "|" & "คณะกรรมการตรวจรับเมื่อวันที่ :|" & pData(CONST_RECEIPT_DATE)
      'Call .AddTable(strFormat2, "", strPrint, pCol)
      .StartTable
         Call .AddTable(strFormat2, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 4)
      .EndTable
      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat2, 3, curY_ver, .currentY)
      
      '.TableBorder = tbAll
      Call Cal_Month_Year
      
      'row 11
       curY_ver = .currentY
      strFormat2 = "<14|<46|<25|<15;"
      strprint = "ระยะรับประกัน :|" & yyResult & " ปี " & mmResult & " เดือน จากวันที่  " & pData(CONST_WARRANTY_EFF_DATE) & " ถึง " & pData(CONST_WARRANTY_EXP_DATE) & _
                     "        " & _
                     "|" & "จดทะเบียนรถวันที่ :|" & pData(CONST_LICENSE_DATE)
      'Call .AddTable(strFormat2, "", strPrint, pCol)
      .StartTable
         Call .AddTable(strFormat2, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 4)
      .EndTable
      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat2, 3, curY_ver, .currentY)
      
      'row 12
      strFormat = "<20|<80;"
      strprint = "ประจำอยู่ที่ (Location) :|" & pData(CONST_OWNER_ORG_CODE) & Space$(3) & pData(CONST_OWNER_ORG_NAME) & ";"
      'Call .AddTable(strFormat, "", strPrint, pCol)
      .StartTable
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable
      
      'row 13
      curY_ver = .currentY
      strFormat2 = "<24|<36|<10|<30;"
      strprint = "หมายเลขตัวรถ (Chassis No.)|" & pData(CONST_CHASSIS_NUM) & "|" & "อยู่ที่ (add)|" & pData(CONST_CHASSIS_POS) & ";"
      'Call .AddTable(strFormat2, "", strPrint, pCol)
      .StartTable
         Call .AddTable(strFormat2, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 4)
      .EndTable
      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat2, 3, curY_ver, .currentY)
      
      '/* =======  หมายเลขตัวรถ========
      .TableBorder = tbAll
      curY = .currentY
      
      '.TableBorder = tbNone
      .TableBorder = tbColumns
      
      .FontBold = True
      strFormat4 = "^30|^70 ;"
'      'เว้นว่าง
      .FontSize = 9
      Call .AddTable(strFormat4, "", "||", pCol)
      .FontSize = 22
       'row 14  data
      strFormat4 = "^30|^70 ;"
      strprint = "หมายเลขตัวรถ" & "|" & pData(CONST_CHASSIS_NUM) & "|"
      Call .AddTable(strFormat4, "", strprint, pCol)
      
      'เว้นว่าง
      .FontSize = 14 + INCRESS_FONT_SIZE
      .FontBold = False
      Call .AddTable(strFormat4, "", "(chassis No.)||", pCol)
      'ซ้าย
      'mVSP.DrawLine mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY
      'ขวา
      'mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      'ล่าง
      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat4, 2, curY, .currentY)
      
      '*/=============end row 14=====================
'      .TableBorder = tbNone
'      'เว้นว่าง
'      .FontSize = 14
'      .FontBold = False
'      strFormat4 = "^30|^70 ;"
'      Call .AddTable(strFormat4, "", "||", pcol)
      
      ''row 15 data

      .TableBorder = tbBox
      curY_ver = .currentY
      strFormat2 = "<27|<33|<10|<30;"
      .FontSize = CONST_FONTSIZEDETAIL + INCRESS_FONT_SIZE
      strprint = "หมายเลขเครื่องยนต์ (Engine No.)|" & pData(CONST_ENGINE_CUR_NUM) & "|" & "อยู่ที่ (add)|" & pData(CONST_ENGINE_POS) & ";"
      'Call .AddTable(strFormat2, "", strPrint, pCol)
      .StartTable
         Call .AddTable(strFormat2, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 4)
      .EndTable
      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat2, 3, curY_ver, .currentY)
      CurY2 = .currentY
            
      '/*============= หมายเลขเครื่องยนต์ ===========
'      .TableBorder = tbNone
'      .FontBold = True
'      .FontSize = 9
'      strFormat4 = "<20|<80 ;"
'       ' เว้นว่าง
'      Call .AddTable(strFormat4, "", "||", pcol)
'      strFormat4 = "^30|^70 ;"
'      .FontSize = 22
'      strprint = "หมายเลขเครื่องยนต์" & "|" & pData(CONST_ENGINE_CUR_NUM) & "|"
'      Call .AddTable(strFormat4, "", strprint, pcol)
'      ' เว้นว่าง
'      .FontSize = 14 + INCRESS_FONT_SIZE
'      .FontBold = False
'      Call .AddTable(strFormat4, "", "(engine No.)||", pcol)
'     .FontSize = CONST_FONTSIZEDETAIL + INCRESS_FONT_SIZE

      '/*============= หมายเหตุ/ข้อมูลเพิ่มเติม ===========
      .TableBorder = tbNone
      strFormat4 = "<21|<79 ;"
      strprint = "หมายเหตุ/ข้อมูลเพิ่มเติม :|" & pData(CONST_REMARK) & ";"
      .StartTable
         Call .AddTable(strFormat4, "", strprint, pCol, , , , , , , , , True)
      .EndTable
      strFormat4 = "<100;"
      'วน Loop  Gen บรรทัดว่าง จนกว่าจะถึงตำแหน่งภาพถ่าย
'      Do While .currentY < 10000
'         .StartTable
'         Call .AddTable(strFormat4, "", Space(1) & "|;", pcol, , , , , , , , , True)
'         .EndTable
'      Loop
      
      .currentY = 10173.6
      'mvsp.DrawLine mvsp.MarginLeft, mvsp.currentY, mvsp.PageWidth - mvsp.MarginRight, mvsp.currentY
      
      'Call DrawLineVerticalSpecial(mvsp, pcol, strFormat4, 2, CurY2, .currentY)
      
      'ซ้าย
      mVSP.DrawLine mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY
      'ขวา
      mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      'ล่าง
      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      
      '*/=============end row 16=====================
      .TableBorder = tbNone
      .FontSize = 14 + INCRESS_FONT_SIZE
      .FontBold = False
      strFormat = "^100|"
      strprint = "ภาพถ่าย|"
      Call .AddTable(strFormat, "", strprint, pCol)
      
      Dim txtHei As Double
      
      '******รูปภาพ ************
      
      If pData(CONST_IMAGE_ID) <> "" Then
         If Not Get_Picture(Errcode) Then
            GoTo BEFORE_EXIT
         End If
         
         'ถ้าขนาดรูปสูงกว่า 3400 จะล้นออกจากทับเส้นด้านบน ต้องทำการเลื่อนตำแหน่งของ Current Y ลงไป (manual adjust)
         picPosTopY = .currentY
         picPosBottomY = picPosTopY + mPic_height + 400
         
         If mPic_height > 3400 Then
            .currentY = .currentY + ((mPic_height - 3400) / 2)
         End If
         
         Set pic = VB.LoadPicture(gAppPathSmtis & pData(CONST_EQ_CON_ID) & "." & pData(CONST_IMAGE_TYPE))
         'Call mVSP.DrawPicture(pic, mVSP.currentX + 400, mVSP.currentY, mPic_width, mPic_height)
         Call PictureDrawCenter(mVSP, pic, .currentY, .currentX, mPic_height, mPic_width, mBorderHeight, mBorderWidth)
      End If
      
      '*************************
         Call .AddTable(strFormat4, "", "||", pCol)
         Call .AddTable(strFormat4, "", "||", pCol)
         Call .AddTable(strFormat4, "", "||", pCol)
         Call .AddTable(strFormat4, "", "||", pCol)
         Call .AddTable(strFormat4, "", "||", pCol)
         Call .AddTable(strFormat4, "", "||", pCol)
         Call .AddTable(strFormat4, "", "||", pCol)
         Call .AddTable(strFormat4, "", "||", pCol)
         Call .AddTable(strFormat4, "", "||", pCol)
         Call .AddTable(strFormat4, "", "||", pCol)
      
     'ซ้าย
      mVSP.DrawLine mVSP.MarginLeft, curY, mVSP.MarginLeft, picPosBottomY
      'ขวา
      mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, picPosBottomY
      'ล่าง
      mVSP.DrawLine mVSP.MarginLeft, picPosBottomY, mVSP.PageWidth - mVSP.MarginRight, picPosBottomY
      strFormat4 = ">15|^35|<5|>15|^35|<5;"
      .FontSize = CONST_FONTSIZEDETAIL + INCRESS_FONT_SIZE + 2
      .FreeLine
      
       page1 = False
      
      .NewPage
      
      '###########################  Page2 ################################
      
      .FontName = G_FONTNAMEDETAIL
      '.FontSize = G_FONTSIZEDETAIL
      .FontSize = 22 + INCRESS_FONT_SIZE
      .FontBold = True
      
      'row 1
      .TableBorder = tbBoxRows
      strFormat = "^100 ;"
      Call .AddTable(strFormat, "", TITLE_NAME1 & "|", pCol)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = CONST_FONTSIZEDETAIL + INCRESS_FONT_SIZE
      .FontBold = G_FONTBOLDDETAIL
      'row 2
      strFormat = "<14|<87;"
      .TableBorder = tbBoxRows
      curY = .currentY
      strprint = "กรมธรรม์เลขที่ :| " & pData(CONST_INSUR_LAW_NO)

      .StartTable
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(taLeftMiddle, tcAlign, 1, 1)
         Call .TableCell(22, tcFontSize, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable
      
      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat, 3, curY, .currentY)
      
      'row 3
      curY = .currentY
       strFormat = "<20|<80;"
       strprint = "ประเภทรถ/ขนาด/ที่นั่ง :|" & pData(CONST_INSUR_LAW_PRICE_NAME)
      .StartTable
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable
      
      'row 4
       strFormat = "<16|<84;"
       strprint = "บริษัทประกันภัย :|" & pData(CONST_INSUR_LAW_COP_NAME)
      .StartTable
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable
                  
      'row 5
      curY_ver = .currentY
      strFormat2 = "<26|<14|<7|<17|<8|<22|<6;"
      strprint = "ระยะเวลาคุ้มครอง ตั้งแต่วันที่ :|" & pData(CONST_INSUR_LAW_EFF_DATE) & " |ถึง |" & pData(CONST_INSUR_LAW_EXP_DATE) & "|ราคา :|" & pData(CONST_INSUR_LAW_PRICE) & "|บาท"
      'Call .AddTable(strFormat2, "", strPrint, pCol, , , , , , , , , True)
      .StartTable
         Call .AddTable(strFormat2, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 4)
         Call .TableCell(True, tcFontBold, 1, 6)
      .EndTable
      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat2, 5, curY_ver, .currentY)
      
      'row 6
      .FontName = G_FONTNAMEDETAIL
      '.FontSize = G_FONTSIZEDETAIL
      .FontSize = 22 + INCRESS_FONT_SIZE
      .FontBold = True
      .TableBorder = tbBoxRows
      strFormat = "^100 ;"
      Call .AddTable(strFormat, "", TITLE_NAME3 & "|", pCol)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = CONST_FONTSIZEDETAIL + INCRESS_FONT_SIZE
      .FontBold = G_FONTBOLDDETAIL
      
      'row 7
      strFormat = "<14|<57|7|22;"
      .TableBorder = tbBoxRows
      curY = .currentY
      strprint = "กรมธรรม์เลขที่ :| " & pData(CONST_INSUR_CLS_NO) & "|ชั้น|" & pData(CONST_INSUR_CLS_TYPE)

      .StartTable
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(taLeftMiddle, tcAlign, 1, 1)
         Call .TableCell(22, tcFontSize, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(taLeftMiddle, tcAlign, 1, 3)
         Call .TableCell(22, tcFontSize, 1, 4)
         Call .TableCell(True, tcFontBold, 1, 4)
      .EndTable
      
      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat, 5, curY, .currentY)
      
      'row 8
       strFormat = "<20|<80;"
       strprint = "ประเภทรถ/ขนาด/ที่นั่ง :|" & pData(CONST_INSUR_CLS_PRICE_NAME)
      .StartTable
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable
      
      'row 9
       strFormat = "<16|<84;"
       strprint = "บริษัทประกันภัย :|" & pData(CONST_INSUR_CLS_COP_NAME)
      .StartTable
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable
            
      'row 10
      curY_ver = .currentY
      strFormat2 = "<26|<14|<7|<17|<8|<22|<6;"
      strprint = "ระยะเวลาคุ้มครอง ตั้งแต่วันที่ :|" & pData(CONST_INSUR_CLS_EFF_DATE) & " |ถึง |" & pData(CONST_INSUR_CLS_EXP_DATE) & "|ราคา :|" & pData(CONST_INSUR_CLS_PRICE) & "|บาท"
      'Call .AddTable(strFormat2, "", strPrint, pCol, , , , , , , , , True)
      .StartTable
         Call .AddTable(strFormat2, "", strprint, pCol, , , , , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 4)
         Call .TableCell(True, tcFontBold, 1, 6)
      .EndTable
      Call DrawLineVerticalSpecial(mVSP, pCol, strFormat2, 5, curY_ver, .currentY)
      
      
       
      .EndDoc
      
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Function Get_Picture(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim mSmtis As clsSmtis
Dim sPathFile As String, sFileName As String
Dim FileID As Long
Dim RetPicWidth As String
Dim RetPicHeight As String
Dim adjPIC As Double
   Get_Picture = False
   Set mSmtis = New clsSmtis
   If pData(CONST_IMAGE_TYPE) <> "" And pData(CONST_IMAGE_ID) <> "" Then
      sPathFile = gAppPathSmtis
      sFileName = pData(CONST_EQ_CON_ID) & "." & pData(CONST_IMAGE_TYPE)
      FileID = pData(CONST_IMAGE_ID)
      If Not mSmtis.Connect(frmEMSS118.SmartTisC, gSmtisConnectType.EQUIP) Then GoTo BEFORE_EXIT
      If Not mSmtis.RecvFile(frmEMSS118.SmartTisC, sPathFile, sFileName, FileID) Then GoTo BEFORE_EXIT
      adjPIC = 1.3
      mPic_width = VB.LoadPicture(sPathFile & sFileName).Width * adjPIC
      mPic_height = VB.LoadPicture(sPathFile & sFileName).Height * adjPIC
      
      Call PictureResize(mPic_height, mPic_width, mBorderHeight * adjPIC, mBorderWidth * adjPIC, RetPicHeight, RetPicWidth)

      mPic_height = RetPicHeight
      mPic_width = RetPicWidth
      
'      If mPic_width > 9000 Then
'         mPic_width = 9000
'      End If
'      If mPic_height > 4700 Then
'         mPic_height = 4700
'      End If
      Call mSmtis.DisConnect(frmEMSS118.SmartTisC)
   End If



   Get_Picture = True

BEFORE_EXIT:
    If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
    If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "Get_Picture")
   Err.Raise gErrhandler.LastErrNo, "Get_Picture", gErrhandler.LastErrMsg
End Function

Private Sub Cal_Month_Year()
On Error GoTo ErrHandle
Dim mmFr As String
Dim yyFr As String
Dim mmTo As String
Dim yyTo As String
Dim sumtotal As Double
Dim mDigit_Y As Long
Dim a, b As String
Dim tmpyyResult As Long
Dim tmpmmResult As Long

   a = Format$(pData(CONST_WARRANTY_EFF_DATE), "mm/yyyy")
   mmFr = Left$(a, 2)
   yyFr = Right(a, 4)
   b = Format$(pData(CONST_WARRANTY_EXP_DATE), "mm/yyyy")
   mmTo = Left$(b, 2)
   yyTo = Right(b, 4)
   sumtotal = ((CDbl(yyTo) * 12) + CDbl(mmTo)) - ((CDbl(yyFr) * 12) + CDbl(mmFr))
   If sumtotal <> 0 Then
      tmpyyResult = Format$(sumtotal / 12, "###.##")
   Else
      tmpyyResult = "0.00"
   End If
   
   If InStr(tmpyyResult, ".") > 0 Then
      mDigit_Y = Left$(yyResult, InStr(yyResult, ".") - 1)
      If Right$(Format$(yyResult, "###.#0"), 3) < 1 Then
         yyResult = 0
      End If
   End If
   tmpyyResult = CDbl(mDigit_Y) + tmpyyResult
   tmpmmResult = sumtotal Mod 12
   yyResult = tmpyyResult
   mmResult = tmpmmResult
   If tmpyyResult = "0" Then yyResult = "-"
   
   If tmpmmResult = "0" Then mmResult = "-"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Cal_Month_Year")
   Err.Raise gErrhandler.LastErrNo, "Cal_Month_Year", gErrhandler.LastErrMsg
End Sub




