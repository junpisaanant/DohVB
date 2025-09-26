VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF604"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit
Option Base 1
Implements ClsReport
Private Const MODULE_NAME = "clsRptEMSF604"
Private Const SCREEN_ID = "EMSF604"
Private Const TITLE_NAME = "พ. 1-28 / 1"
Private Const TITLE_NAME2 = "แบบใบตรวจรับพัสดุ"
Private Const TITLE_NAME3 = "กรมทางหลวง"
Private Const TITLE_NAME4 = "เริ่มใช้ 19 ธ.ค. 45"
Private Const C_ORIENTATION = orPortrait

Private Const C_HEAD_FILE_FORMAT As String = "<100" & VSP_NEW_LINE
Private Const COLUMN_FORMAT  As String = "^10|^8|^10|^50|^22" & VSP_NEW_LINE
Private Const COLUMN_FORMAT1  As String = "^10|^8|^10|^50|^10|^12" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "^10|^8|^10|<50|>10|>12" & VSP_NEW_LINE

Private Const BOXCHECKYES = "þ"
Private Const BOXCHECKNO = "o"

Private Const BOXCHECKNO_VALUE = 0

Private Const CONST_COL_COUNT_ARR1 = 5
Private Const CONST_NO = 0
Private Const CONST_QUANTITY = 1
Private Const CONST_UNIT_SHORT_NAME = 2
Private Const CONST_PART_NAME = 3
Private Const CONST_PRICE = 4

Private F128_ID As String
Private Org_ID As String
Private Org_Code As String
Private Org_Name As String
Private BUDGET_TYPE As String
Private F101_ID As String
Private F101_NO As String
Private F101_DATE As String
Private Req_Type As String
Private Req_Type_Desc As String
Private PROCURE_TYPE As String
Private PROCURE_METHOD As String
Private PROCURE_METHOD_DESC As String
Private COMMITTEE1_NAME As String
Private COMMITTEE1_POS As String
Private COMMITTEE1_RES As String
Private COMMITTEE2_NAME As String
Private COMMITTEE2_POS As String
Private COMMITTEE2_RES As String
Private COMMITTEE3_NAME As String
Private COMMITTEE3_POS As String
Private COMMITTEE3_RES As String
''''''''''''''''''''''''''''''''''''''''''''''
Private supplier_name As String
Private NEW_FLAG As String
Private PLAN_CODE As String
Private PLAN_NAME As String
Private FUND_CODE As String
Private MONEY_CODE As String
Private RELATE_BUDGET_CODE As String
Private ACT_CODE As String
Private ACT_NAME As String
Private BUDGET_CODE As String
Private BUDGET_NAME As String
Private FUND_RESERVE_NO As String
Private amount As String
Private GF_NO As String
Private GF_DATE As String
Private PO_NO As String
Private FINE_STATUS As String
Private DEBIT_STATUS As String

'''''''''''''''''''''''''''''''''''''''''''''''
Private f128_no As String
Private f128_date As String
Private CONSIGN_LOC As String
Private PART_TYPE As String

Private DOC_COUNT As Long
Private F020_id() As String
Private F020_NO() As String
Private F020_DATE() As String
Private PART_REQ_ID() As String
Private DOC_NO() As String
Private DOC_DATE() As String
Private SERVICE_PRIVATE_ID() As String
Private START_DATE() As String

Private F1281_NO As String
Private F1281_DATE_P3 As String
Private EXPIRE_DATE_P2 As String
Private CONSIGNEE_NAME As String
Private CONSIGNEE_POS As String
Private CONSIGNEE_DATE As String
Private BUDGET_YEAR As String
Private DESC1 As String
Private DESC2 As String
Private DESC3 As String
Private DESC4 As String
Private DESC5 As String
Private DESC6 As String
Private DESC62 As String
Private DESC7 As String
Private DESC72 As String
Private DESC73 As String
Private DESC74 As String
Private DESC8 As String
Private DESC9 As String
Private DESC10 As String

Private CODE1 As String
Private CODE2 As String
Private CODE3 As String
Private CODE4 As String
Private CODE5 As String
Private CODE6 As String
Private CODE62 As String
Private CODE7 As String
Private CODE72 As String
Private CODE73 As String
Private CODE74 As String
Private CODE9 As String

Private AMOUNT5 As String
Private AMOUNT6 As String
Private AMOUNT62 As String
Private AMOUNT7 As String
Private AMOUNT72 As String
Private AMOUNT73 As String
Private AMOUNT74 As String

Private APPR_SEQ As String
Private APPR_DATE As String
Private DOC_STATUS As String
Private CREATE_USER As String
Private CREATE_DATETIME As String
Private UPDATE_USER As String
Private UPDATE_DATETIME As String
Private CONSIGNEE_REMARK As String
Private MOF_DOC_NO As String
Private MOF_DOC_DATE As String

Private FINE_FLAG As String
Private FINE_AMOUNT As String
Private FINE_REMARK As String

Private Const SERVICE_COLUMN_COUNT = 5
Private Const SERVICE_CONST_QUANTITY = 0
Private Const SERVICE_CONST_UNIT = 1
Private Const SERVICE_CONST_DESCRIPTION = 2
Private Const SERVICE_CONST_PRICE = 3
Private Const SERVICE_CONST_NO = 4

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
Private oldORG_NAME As String
Private Image_pic As Image
Private mPic_width As String
Private mPic_height As String
Dim Rowcount As Long
Dim rcode As Long
Dim pData() As String
Dim mXX As Long
Dim mYY As Long
Dim OverRow As Boolean
Dim strprint As String
Dim pCol() As Long
Dim strformat As String
Dim allPage As Double
Dim n As Long
'Dim strprint As String
'Dim pDataReturn() As String
'Dim mStartYHeader As Double
'Dim mLastYofPage As Double
'Dim yyResult As Long
'Dim mmResult As Long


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

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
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

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   
'   Set mcgrdArray = New CgrdArray
   
   If Not Operate(errcode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
'   Call Operate
   Previews = True
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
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
'   Dim pCol() As Long
   
   With mVSP
      
      'TextAlign = mVSP.TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      
      
      ' ======= Default Report Head  ================

  
      .TextAlign = taRightTop
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12
      .FontBold = G_FONTBOLDDETAIL
      .Text = TITLE_NAME & vbCrLf
      .TextAlign = taCenterTop
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 16
      .FontBold = G_FONTBOLDTOP
      .Text = TITLE_NAME2
      .TextAlign = taRightTop
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12
      .FontBold = G_FONTBOLDDETAIL
      .Text = TITLE_NAME3 & vbCrLf
      .Text = TITLE_NAME4 & vbCrLf
      
  
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub




Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
   GetData = False


   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "F1281_NO", mParam("F1281_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", mParam("BUDGET_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   
   
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'###################################  CALL SERVICE  ####################################'

'   rcode = gSASc.CallService("E6_GetF128_1", pSASD, 360)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_GetF128_1" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_GetF128_1", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

'   Output Data
   
      F128_ID = gSASc.SASDGetValue(rcode, "F128_ID")
      Org_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
      Org_Code = gSASc.SASDGetValue(rcode, "ORG_CODE")
      Org_Name = gSASc.SASDGetValue(rcode, "ORG_NAME")
      BUDGET_TYPE = gSASc.SASDGetValue(rcode, "BUDGET_TYPE")
      F101_ID = gSASc.SASDGetValue(rcode, "F101_ID")
      F101_NO = gSASc.SASDGetValue(rcode, "F101_NO")
      F101_DATE = gSASc.SASDGetValue(rcode, "F101_DATE")
                  
      Req_Type = gSASc.SASDGetValue(rcode, "REQ_TYPE")
      Req_Type_Desc = Get_Return_Value_Name("REQ_TYPE", Req_Type)
      
      
      PROCURE_TYPE = gSASc.SASDGetValue(rcode, "PROCURE_TYPE")
      PROCURE_METHOD = gSASc.SASDGetValue(rcode, "PROCURE_METHOD")
      PROCURE_METHOD_DESC = gSASc.SASDGetValue(rcode, "PROCURE_METHOD_DESC")

      PROCURE_METHOD = PROCURE_METHOD_DESC
      
      COMMITTEE1_NAME = gSASc.SASDGetValue(rcode, "COMMITTEE1_NAME")
      COMMITTEE1_POS = gSASc.SASDGetValue(rcode, "COMMITTEE1_POS")
      COMMITTEE1_RES = gSASc.SASDGetValue(rcode, "COMMITTEE1_RES")
      COMMITTEE2_NAME = gSASc.SASDGetValue(rcode, "COMMITTEE2_NAME")
      COMMITTEE2_POS = gSASc.SASDGetValue(rcode, "COMMITTEE2_POS")
      COMMITTEE2_RES = gSASc.SASDGetValue(rcode, "COMMITTEE2_RES")
      COMMITTEE3_NAME = gSASc.SASDGetValue(rcode, "COMMITTEE3_NAME")
      COMMITTEE3_POS = gSASc.SASDGetValue(rcode, "COMMITTEE3_POS")
      COMMITTEE3_RES = gSASc.SASDGetValue(rcode, "COMMITTEE3_RES")
      
          
      supplier_name = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME")
      PLAN_CODE = gSASc.SASDGetValue(rcode, "PLAN_CODE")
      PLAN_NAME = gSASc.SASDGetValue(rcode, "PLAN_NAME")
      FUND_CODE = gSASc.SASDGetValue(rcode, "FUND_CODE")
      MONEY_CODE = gSASc.SASDGetValue(rcode, "MONEY_CODE")
      RELATE_BUDGET_CODE = gSASc.SASDGetValue(rcode, "RELATE_BUDGET_CODE")
      ACT_CODE = gSASc.SASDGetValue(rcode, "ACT_CODE")
      ACT_NAME = gSASc.SASDGetValue(rcode, "ACT_NAME")
      BUDGET_CODE = gSASc.SASDGetValue(rcode, "BUDGET_CODE")
      BUDGET_NAME = gSASc.SASDGetValue(rcode, "BUDGET_NAME")
      FUND_RESERVE_NO = gSASc.SASDGetValue(rcode, "FUND_RESERVE_NO")
      amount = gSASc.SASDGetValue(rcode, "AMOUNT")
      GF_NO = gSASc.SASDGetValue(rcode, "GF_NO")
      GF_DATE = gSASc.SASDGetValue(rcode, "GF_DATE")
      PO_NO = gSASc.SASDGetValue(rcode, "PO_NO")
      

      f128_no = gSASc.SASDGetValue(rcode, "F128_NO")
      f128_date = gSASc.SASDGetValue(rcode, "F128_DATE")
                        
      CONSIGN_LOC = gSASc.SASDGetValue(rcode, "CONSIGN_LOC")
      PART_TYPE = gSASc.SASDGetValue(rcode, "PART_TYPE")
      
      '#################### OPTION #######################
      DOC_COUNT = val(SASDGetValue(gSASc, rcode, "DOC_COUNT"))
      
      ReDim F020_id(0 To DOC_COUNT) As String
      ReDim F020_NO(0 To DOC_COUNT) As String
      ReDim F020_DATE(0 To DOC_COUNT) As String
      ReDim PART_REQ_ID(0 To DOC_COUNT) As String
      ReDim DOC_NO(0 To DOC_COUNT) As String
      ReDim DOC_DATE(0 To DOC_COUNT) As String
      ReDim SERVICE_PRIVATE_ID(0 To DOC_COUNT) As String
      ReDim START_DATE(0 To DOC_COUNT) As String
      
      For i = 0 To DOC_COUNT - 1
         If Req_Type <> gFlagForRepair.Private Then
            F020_NO(i) = SASDGetValue_Array(gSASc, rcode, "F020_NO", i)
            F020_DATE(i) = SASDGetValue_Array(gSASc, rcode, "F020_DATE", i)
            DOC_NO(i) = SASDGetValue_Array(gSASc, rcode, "DOC_NO", i)
            DOC_DATE(i) = SASDGetValue_Array(gSASc, rcode, "DOC_DATE", i)
         Else
            DOC_NO(i) = SASDGetValue_Array(gSASc, rcode, "DOC_NO", i)
            START_DATE(i) = SASDGetValue_Array(gSASc, rcode, "START_DATE", i)
         End If
         
         F020_id(i) = SASDGetValue_Array(gSASc, rcode, "F020_ID", i)
         PART_REQ_ID(i) = SASDGetValue_Array(gSASc, rcode, "PART_REQ_ID", i)
         SERVICE_PRIVATE_ID(i) = SASDGetValue_Array(gSASc, rcode, "SERVICE_PRIVATE_ID", i)
      Next i
      
      
      '################### END OPTION ######################
   
      F1281_NO = gSASc.SASDGetValue(rcode, "F1281_NO")
      F1281_DATE_P3 = gSASc.SASDGetValue(rcode, "F1281_DATE")
            
      EXPIRE_DATE_P2 = gSASc.SASDGetValue(rcode, "EXPIRE_DATE")
                  
      CONSIGNEE_NAME = gSASc.SASDGetValue(rcode, "CONSIGNEE_NAME")
      CONSIGNEE_POS = gSASc.SASDGetValue(rcode, "CONSIGNEE_POS")
      CONSIGNEE_DATE = gSASc.SASDGetValue(rcode, "CONSIGNEE_DATE")
      
            
      BUDGET_YEAR = gSASc.SASDGetValue(rcode, "BUDGET_YEAR")
      DESC1 = gSASc.SASDGetValue(rcode, "DESC_1")
      DESC2 = gSASc.SASDGetValue(rcode, "DESC_2")
      DESC3 = gSASc.SASDGetValue(rcode, "DESC_3")
      DESC4 = gSASc.SASDGetValue(rcode, "DESC_4")
      DESC5 = gSASc.SASDGetValue(rcode, "DESC_5")
      DESC6 = gSASc.SASDGetValue(rcode, "DESC_6")
      DESC62 = gSASc.SASDGetValue(rcode, "DESC_62")
      DESC7 = gSASc.SASDGetValue(rcode, "DESC_7")
      DESC72 = gSASc.SASDGetValue(rcode, "DESC_72")
      DESC73 = gSASc.SASDGetValue(rcode, "DESC_73")
      DESC74 = gSASc.SASDGetValue(rcode, "DESC_74")
      DESC8 = gSASc.SASDGetValue(rcode, "DESC_8")
      DESC9 = gSASc.SASDGetValue(rcode, "DESC_9")
      DESC10 = gSASc.SASDGetValue(rcode, "DESC_10")
      
      CODE1 = gSASc.SASDGetValue(rcode, "CODE_1")
      CODE2 = gSASc.SASDGetValue(rcode, "CODE_2")
      CODE3 = gSASc.SASDGetValue(rcode, "CODE_3")
      CODE4 = gSASc.SASDGetValue(rcode, "CODE_4")
      CODE5 = gSASc.SASDGetValue(rcode, "CODE_5")
      CODE6 = gSASc.SASDGetValue(rcode, "CODE_6")
      CODE62 = gSASc.SASDGetValue(rcode, "CODE_62")
      CODE7 = gSASc.SASDGetValue(rcode, "CODE_7")
      CODE72 = gSASc.SASDGetValue(rcode, "CODE_72")
      CODE73 = gSASc.SASDGetValue(rcode, "CODE_73")
      CODE74 = gSASc.SASDGetValue(rcode, "CODE_74")
      CODE9 = gSASc.SASDGetValue(rcode, "CODE_9")
      
      AMOUNT5 = CDbl_EX(gSASc.SASDGetValue(rcode, "AMOUNT_5"))
      AMOUNT6 = CDbl_EX(gSASc.SASDGetValue(rcode, "AMOUNT_6"))
      AMOUNT62 = CDbl_EX(gSASc.SASDGetValue(rcode, "AMOUNT_62"))
      AMOUNT7 = CDbl_EX(gSASc.SASDGetValue(rcode, "AMOUNT_7"))
      AMOUNT72 = CDbl_EX(gSASc.SASDGetValue(rcode, "AMOUNT_72"))
      AMOUNT73 = CDbl_EX(gSASc.SASDGetValue(rcode, "AMOUNT_73"))
      AMOUNT74 = CDbl_EX(gSASc.SASDGetValue(rcode, "AMOUNT_74"))
      
      APPR_SEQ = gSASc.SASDGetValue(rcode, "APPR_SEQ")
      APPR_DATE = gSASc.SASDGetValue(rcode, "APPR_DATE")
                  
      DOC_STATUS = gSASc.SASDGetValue(rcode, "DOC_STATUS")
      CREATE_USER = gSASc.SASDGetValue(rcode, "CREATE_USER")
      CREATE_DATETIME = gSASc.SASDGetValue(rcode, "CREATE_DATETIME")
      UPDATE_USER = gSASc.SASDGetValue(rcode, "UPDATE_USER")
      UPDATE_DATETIME = gSASc.SASDGetValue(rcode, "UPDATE_DATETIME")
      CONSIGNEE_REMARK = gSASc.SASDGetValue(rcode, "REMARK")
      MOF_DOC_NO = gSASc.SASDGetValue(rcode, "MOF_DOC_NO")
      MOF_DOC_DATE = gSASc.SASDGetValue(rcode, "MOF_DOC_DATE")
   
      FINE_FLAG = gSASc.SASDGetValue(rcode, "FINE_FLAG")
      FINE_AMOUNT = gSASc.SASDGetValue(rcode, "FINE_AMOUNT")
      FINE_REMARK = gSASc.SASDGetValue(rcode, "FINE_REMARK")
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strType As String
Dim strDateconsign As String
Dim strMonthconsign As String
Dim strDate_mof As String
Dim strMonth_mof As String
Dim row2Type As String
Dim pY2 As Double
Dim strRetData() As String
Dim strTmp As String
Dim lngRowCount As Long

Dim mLastY As Double
Dim mEndY As Double

   Operate = False
     With mVSP

      If Not GetData(errcode) Then GoTo BEFORE_EXIT
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = 200 'G_MARGINBOTTOM
      .MarginLeft = 500 'G_MARGINLEFT
      .MarginRight = 500 'G_MARGINRIGHT
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      
      m_PWidth = mVSP.PageWidth
      m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
      

'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = 14
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbNone
      strformat = "<65|<35" & VSP_NEW_LINE
      strprint = "1.  สัญญา / ใบสั่งซื้อ / ใบสั่งจ้างเลขที่  " & f128_no & "|" & "ลงวันที่  " & ThaiShortDate(f128_date) & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      strformat = "<45|<20|<35" & VSP_NEW_LINE
      'strformat = "<15|<10|<35|<40;"
      If Req_Type <> gFlagForRepair.Private Then
         'จัดจ้าง
         row2Type = "จัดซื้อ"
         'mVSP.DrawLine .MarginLeft + 1250, .currentY + 180, .MarginLeft + 1825, .currentY + 180
      Else
         'จัดซื้อ
         row2Type = "จัดจ้าง"
         'mVSP.DrawLine .MarginLeft + 400, .currentY + 180, .MarginLeft + 850, .currentY + 180
      End If
      
      strprint = "2.  " & row2Type & " โดยวิธี  " & PROCURE_METHOD & "|" & "ประเภท " & PART_TYPE & "|" & "ผู้ขาย/ผู้รับจ้าง " & supplier_name & VSP_NEW_LINE
      
      
      mLastY = .currentY
      Call .AddTable_MAdj(strformat, strprint, pCol(), "0|0|0.95")
      
      
      
'      strformat = "<30|<70;"
'      If Req_Type <> gFlagForRepair.Private Then
'         If DOC_NO <> "" Then
'            strprint = "3.  ใบเบิกเลขที่  " & DOC_NO & "|" & "ลงวันที่  " & ThaiShortDate(DOC_DATE) & ";"
'         ElseIf F020_NO <> "" Then
'            strprint = "3.  ใบเบิกเลขที่  " & F020_NO & "|" & "ลงวันที่  " & ThaiShortDate(F020_DATE) & ";"
'         End If
'      Else
'         strprint = "3.  ใบเบิกเลขที่  " & DOC_NO & "|" & "ลงวันที่  " & ThaiShortDate(START_DATE) & ";"
'      End If
      
      strformat = "<100|" & VSP_NEW_LINE
      strprint = "3.  ใบเบิก "
      lngRowCount = 0
      If Req_Type <> gFlagForRepair.Private Then
            For i = 0 To DOC_COUNT - 1
               If DOC_NO(i) <> "" Then
                  strTmp = strprint & "เลขที่  " & DOC_NO(i) & " " & "ลงวันที่ " & ThaiShortDate(DOC_DATE(i))
                  Call CalText(mVSP, strformat, strTmp, 1, strRetData)
                  If UBound(strRetData) > lngRowCount Then
                     strprint = strprint & vbCrLf
                     lngRowCount = lngRowCount + 1
                  End If
                  
                   If i <> 0 Then strprint = strprint & ", "
                  strprint = strprint & "เลขที่  " & DOC_NO(i) & " " & "ลงวันที่ " & ThaiShortDate(DOC_DATE(i))
                  
               ElseIf F020_NO(i) <> "" Then
                  strTmp = strprint & "เลขที่  " & F020_NO(i) & " " & "ลงวันที่ " & ThaiShortDate(F020_DATE(i))
                  Call CalText(mVSP, strformat, strTmp, 1, strRetData)
                  If UBound(strRetData) > lngRowCount Then
                     strprint = strprint & vbCrLf
                     lngRowCount = lngRowCount + 1
                  End If
                  
                  If i <> 0 Then strprint = strprint & ", "
                  strprint = strprint & "เลขที่  " & F020_NO(i) & " " & "ลงวันที่ " & ThaiShortDate(F020_DATE(i))
                  
               End If
               
            Next i
            
      Else
         For i = 0 To DOC_COUNT - 1
            strTmp = strprint & "เลขที่  " & DOC_NO(i) & " " & "ลงวันที่ " & ThaiShortDate(START_DATE(i))
            Call CalText(mVSP, strformat, strTmp, 1, strRetData)
'            If UBound(strRetData) > lngRowCount Then
'               strprint = strprint & vbCrLf
'               lngRowCount = lngRowCount + 1
'            End If
            
            If i <> 0 Then strprint = strprint & ", "
            strprint = strprint & "เลขที่  " & DOC_NO(i) & " " & "ลงวันที่ " & ThaiShortDate(START_DATE(i))
         Next i
         
      End If
      
      strprint = strprint & "|" & VSP_NEW_LINE
      
      'Call .AddTable(strformat, "", strprint, pCol(), , , , , , True)
      Call .AddTable_MAdj(strformat, strprint, pCol(), "0.96|")
      strformat = "<100 " & VSP_NEW_LINE
      strprint = "4.  วันสิ้นสุดการส่งมอบพัสดุ / งาน  " & ThaiShortDate(EXPIRE_DATE_P2) & "|"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      strprint = "5.  ตรวจรับแล้วส่งพัสดุไปที่  " & CONSIGN_LOC & "|"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      mEndY = .currentY
      
      'strprint = "|ผู้ขาย/ผู้รับจ้าง " & supplier_name & ""
      strformat = "<60|<40" & VSP_NEW_LINE
      
      .currentY = mLastY
      'Call .AddTable_MAdj(strformat, strprint, pCol, "0|0.95")
      
      .currentY = mEndY
      
      .FontBold = True
      .FontSize = 16
      strprint = "ส่วนที่ 1. สำหรับคณะกรรมการตรวจรับพัสดุ" & "|"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 14
      .FontBold = G_FONTBOLDDETAIL
      mYY = .currentY
      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      strprint = Space$(14) & "คณะกรรมการตรวจรับพัสดุได้ทำการตรวจรับพัสดุที่จัดซื้อ / จัดจ้าง ตามสัญญา / ใบสั่งซื้อ/จ้าง ข้างต้น ไว้ถูกต้องครบถ้วนแล้ว" & "|" & VSP_NEW_LINE
      Call .AddTable("<100|" & VSP_NEW_LINE, "", strprint, pCol, , , , , , True)
      
      strformat = "^28|^2|<35|^2|<33" & VSP_NEW_LINE
      If FINE_FLAG = "Y" Then
         strprint = "|" & CheckBoxYesNO("Y") & "|" & "มีค่าปรับ" & Format_Number(FINE_AMOUNT, 2, True) & " บาท" & "|" & CheckBoxYesNO("N") & "|" & "ไม่มีค่าปรับ"
      Else
         strprint = "|" & CheckBoxYesNO("N") & "|" & "มีค่าปรับ" & "|" & CheckBoxYesNO("Y") & "|" & "ไม่มีค่าปรับ"
      End If
      .StartTable
      Call .AddTable_MAdj(strformat, strprint, pCol, "0|0|0|0|0")
      Call .TableCell("Wingdings", tcFontName, 1, 2)
      Call .TableCell("Wingdings", tcFontName, 1, 4)
      .EndTable
      

      
      
      strformat = "^100" & VSP_NEW_LINE
      strprint = "ตรวจรับเมื่อวันที่..........เดือน.................พ.ศ. ............." & "|"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      .FreeLine
      
      If COMMITTEE2_NAME <> "" Then
         strprint = "ลงนาม..........................................................ประธานกรรมการตรวจรับพัสดุ" & "|"
      Else
         strprint = "ลงนาม..........................................................เจ้าหน้าที่ตรวจรับพัสดุ" & "|"
      End If
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      If COMMITTEE1_NAME = "" Then
         COMMITTEE1_NAME = "......................................................"
      End If
      If COMMITTEE2_NAME = "" Then
         COMMITTEE2_NAME = "......................................................"
      End If
      If COMMITTEE3_NAME = "" Then
         COMMITTEE3_NAME = "......................................................"
      End If
      If COMMITTEE1_POS = "" Then
         COMMITTEE1_POS = "......................................................................"
      End If
      If COMMITTEE2_POS = "" Then
         COMMITTEE2_POS = "......................................................................"
      End If
      If COMMITTEE3_POS = "" Then
         COMMITTEE3_POS = "......................................................................"
      End If
      
      
      
      
      strprint = "( " & COMMITTEE1_NAME & " )  ตำแหน่ง  " & COMMITTEE1_POS & "|"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      .FreeLine
      
      strformat = "^50|^50" & VSP_NEW_LINE
      strprint = "ลงนาม...................................................................กรรมการ" & "|" & "ลงนาม...................................................................กรรมการ"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      strprint = "( " & COMMITTEE2_NAME & " )" & "|" & "( " & COMMITTEE3_NAME & " )"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      strprint = "ตำแหน่ง  " & COMMITTEE2_POS & "|" & "ตำแหน่ง  " & COMMITTEE3_POS
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      Call .AddTable(strformat, "", "|" & VSP_NEW_LINE, pCol, , , , , , True)
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
      Call .DrawLine(.MarginLeft, mYY, .MarginRight, .currentY)
      Call .DrawLine(.PageWidth - .MarginRight, mYY, .PageWidth - .MarginRight, .currentY)
      
      Call .AddTable(strformat, "", "|" & VSP_NEW_LINE, pCol, , , , , , True)
      .FontBold = True
      .FontSize = 16
      strformat = "<100" & VSP_NEW_LINE
      strprint = "ส่วนที่ 2. สำหรับเจ้าหน้าที่พัสดุ" & "|"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 14
      .FontBold = G_FONTBOLDDETAIL
      mYY = .currentY
      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      'strformat = "^!5|<35|^!5|<46|^9;"
      strformat = "^!4|<30|<!4|^56" & VSP_NEW_LINE
      strprint = "ก." & "|" & "สำหรับเจ้าหน้าที่หน่วยงานผู้รับพัสดุ" & "|" & "ข." & "|" & "สำหรับเจ้าหน้าที่หน่วยงานผู้ทำสัญญา" '& "|" & "รหัส"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      
      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      If BUDGET_YEAR = "" Then
         BUDGET_YEAR = "..................."
      End If
      strformat = "<34|^5|^56|^5" & VSP_NEW_LINE
      strprint = "||" & "ปีงบประมาณ  " & BUDGET_YEAR & "|"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      Call DrawLineHorizonSpecial(mVSP, pCol, strformat, 2, 4)
      pY2 = .currentY
      strformat = "<34|^46|^20" & VSP_NEW_LINE
      strprint = Space$(14) & "ข้าพเจ้า ได้รับพัสดุ / งานจ้าง ที่" & "|รายการ|รหัส"
      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)
      Call DrawLineHorizonSpecial(mVSP, pCol, strformat, 2, 3)
'1
      If DESC1 = "" Then
         DESC1 = "..........................................................................."
      End If
      If CODE1 = "" Then
         CODE1 = "..........."
      End If
      
      If PLAN_NAME = "" Then
         PLAN_NAME = strDup(90, ".")
      End If
      If PLAN_CODE = "" Then
         PLAN_CODE = "..........."
      End If

      strformat = "<34|<46|^20" & VSP_NEW_LINE
      strprint = "   คณะกรรมการตรวจรับพัสดุตามส่วนที่ 1" & "|" & "แผนงาน  " & PLAN_NAME & "|" & PLAN_CODE
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
      
'2
      If DESC2 = "" Then
         DESC2 = "........................................................"
      End If
      If CODE2 = "" Then
         CODE2 = "..........."
      End If
      
       DESC2 = "......................................................... "
       CODE2 = "..........."
       
      strprint = "   ไว้ถูกต้องครบถ้วนแล้ว" & "||"
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
'      '*****
      If DESC9 = "" Then
         DESC9 = "......................................................................."
      End If
      If CODE9 = "" Then
         CODE9 = "..........."
      End If
      If FUND_CODE = "" Then
         FUND_CODE = "..........."
      End If
      
      strprint = "|" & "รหัสศูนย์ต้นทุน  |" & FUND_CODE
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
      '*****/
'3
      If DESC3 = "" Then
         DESC3 = "..........................................................................."
      End If
      If CODE3 = "" Then
         CODE3 = "..........."
      End If
      If MONEY_CODE = "" Then
         MONEY_CODE = "..........."
      End If
      strprint = "|" & "รหัสแหล่งของเงิน  |" & MONEY_CODE
      
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
'4
      If DESC4 = "" Then
         DESC4 = "............................................."
      End If
      If CODE4 = "" Then
         CODE4 = "..........."
      End If
      If BUDGET_CODE = "" Then
         BUDGET_CODE = "..........."
      End If
      strprint = "(ลงนาม)......................................................" & "|" & "รายการผูกพันงบประมาณ |"
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
'5
      If CONSIGNEE_NAME = "" Then
         CONSIGNEE_NAME = "..............................................."
      End If
      If CONSIGNEE_POS = "" Then
         CONSIGNEE_POS = "..............................................."
      End If
      If DESC5 = "" Then
         DESC5 = ".........................................."
      End If
      If CODE5 = "" Then
         CODE5 = "..........."
      End If
      If AMOUNT5 = "0" Then
         AMOUNT5 = "..........."
      Else
         AMOUNT5 = Format_Number(CDbl(AMOUNT5), 2)
      End If
      
      If ACT_NAME = "" Then
         ACT_NAME = strDup(75, ".")
      End If
      If ACT_CODE = "" Then
         ACT_CODE = "..........."
      End If
   
      strformat = "^34|<46|^20" & VSP_NEW_LINE
      strprint = "( " & CONSIGNEE_NAME & " )" & "|" & "รหัสกิจกรรมหลัก  " & ACT_NAME & "|" & ACT_CODE
      Call .AddTable_MAdj(strformat, strprint, pCol, "||0.9")
'6
      If DESC6 = "" Then
         DESC6 = ""
      End If
      If CODE6 = "" Then
         CODE6 = "..........."
      End If
      If AMOUNT6 = "0" Then
         AMOUNT6 = "................"
      Else
         AMOUNT6 = Format_Number(CDbl(AMOUNT6), 2)
      End If
      DESC6 = strDup(89, ".")
      CODE6 = "..........."
      
           
      
      If BUDGET_NAME = "" Then
         BUDGET_NAME = strDup(76, ".")
      End If
      If BUDGET_CODE = "" Then
         BUDGET_CODE = "..........."
      End If
      
      
      
      strformat = "^34|<46|^20" & VSP_NEW_LINE
      
      strprint = "ตำแหน่ง  " & CONSIGNEE_POS & "|" & "รหัสงบประมาณ   " & BUDGET_NAME & "|" & BUDGET_CODE
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
'62
      If Len(CONSIGNEE_DATE) <> 0 Then
         strDateconsign = ThaiDate(CONSIGNEE_DATE)
         strMonthconsign = Mid$(strDateconsign, 4, 2)
         strprint = "วันที่ " & Format$(Left$(strDateconsign, 2), "##") & " เดือน " & LongMonthTH(val(strMonthconsign)) & " พ.ศ. " & Right$(strDateconsign, 4) & "|" '
       Else
         strprint = "วันที่ .........เดือน...............พ.ศ...........  " & "|"
      End If
      
      
      If DESC62 = "" Then
         DESC62 = "......................................................"
      End If
      If CODE62 = "" Then
         CODE62 = "..........."
      End If
      If AMOUNT62 = "0" Then
         AMOUNT62 = "................"
      Else
         AMOUNT62 = Format_Number(CDbl(AMOUNT62), 2)
      End If
      
     If FUND_RESERVE_NO = "" Then
         FUND_RESERVE_NO = "..........."
      End If
      strprint = strprint & "เลขที่เอกสารสำรองเงิน |" & FUND_RESERVE_NO
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
'7
      If DESC7 = "" Then
         DESC7 = ".................................................................."
      End If
      If CODE7 = "" Then
         CODE7 = "..........."
      End If
      If AMOUNT7 = "0" Then
         AMOUNT7 = "................"
      Else
         AMOUNT7 = Format_Number(CDbl(AMOUNT7), 2)
      End If
      



   Call .DrawLine(.MarginLeft + (80 / 100 * m_LWidth), pY2, .MarginLeft + (80 / 100 * m_LWidth), .currentY)
   Call DrawLineHorizonSpecial(mVSP, pCol, strformat, 2, 3)
      If amount = "" Then
           amount = strDup(118, ".")
      Else
           amount = Format_Number(CDbl(amount), 2)
      End If
      strformat = "<34|<10|^51|<5" & VSP_NEW_LINE
  
      strprint = "|" & "จำนวนเงิน|" & amount & "|บาท"
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
      
      If APPR_SEQ = "" Then
         APPR_SEQ = "..............."
      End If

      If GF_NO = "" Then
         GF_NO = strDup(69, ".")
      End If
      
      
      strformat = "<34|<8|^32|^10|^15" & VSP_NEW_LINE
      strprint = "|เลขที่ GF|" & GF_NO & "|ลงวันที่|"
      If GF_DATE <> "" Then
         strprint = strprint & ThaiShortDate(GF_DATE) & "||"
      Else
         strprint = strprint & "............................||"
      End If
      
      
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
      
      If PO_NO = "" Then
         PO_NO = strDup(128, ".")
      End If
     
      strformat = "<34|<8|^58" & VSP_NEW_LINE
      strprint = "|" & "เลขที่ PO|" & PO_NO
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
      
      
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
      Call .DrawLine(.MarginLeft, mYY, .MarginRight, .currentY)
      Call .DrawLine(.MarginLeft + (34 / 100 * m_LWidth), mYY, .MarginLeft + (34 / 100 * m_LWidth), .currentY)
      ''Call .DrawLine(.MarginLeft + (81 / 100 * m_LWidth), pY2, .MarginLeft + (81 / 100 * m_LWidth), .currentY)
      
      Call .DrawLine(.PageWidth - .MarginRight, mYY, .PageWidth - .MarginRight, .currentY)
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
    
      
      
      strformat = ">15|<85" & VSP_NEW_LINE
      strprint = "จัดทำ 3 ฉบับ|ฉบับที่ 1   หน่วยงานผู้เบิก - จ่ายเงิน" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
      
      strprint = "|ฉบับที่ 2   หน่วยงานพัสดุไว้ลงบัญชีวัสดุ / ทะเบียนครุภัณฑ์" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
      
      
      strprint = "|ฉบับที่ 3   ผู้ขาย / ผู้รับจ้าง" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, pCol, , , , , False, True)
      
    
      .EndDoc
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With

   Operate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function
Private Function strDup(pAmount As Long, dup As String) As String
   Dim i As Long
   Dim s As String
   For i = 1 To pAmount
      s = s & dup
   Next i
   strDup = s
End Function
Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim dblLastY As Double
Dim lpos() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String

   If Not mblnPrintHeader Then Exit Sub

         
      mVSP.FontSize = 12
      mVSP.TableBorder = tbBottom
      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY + 20, mVSP.MarginLeft + m_LWidth, mVSP.currentY + 20
      dblLastY = mVSP.currentY
      mVSP.TableBorder = tbColumns
      m_strFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos())
      sTableHead = "||||ราคา" & VSP_NEW_LINE
      Call mVSP.AddTable(m_strFormats(1), "", sTableHead, pCol())
      mVSP.DrawLine mVSP.MarginLeft + (78 / 100 * m_LWidth), mVSP.currentY, mVSP.MarginLeft + (100 / 100 * m_LWidth), mVSP.currentY
      m_strFormats(2) = VSP_CalTable(COLUMN_FORMAT1, m_LWidth, lpos())
      sTableHead = "ลำดับที่|จำนวน|หน่วยนับ |รายการ|หน่วยละ|รวม" & VSP_NEW_LINE
      Call mVSP.AddTable(m_strFormats(2), "", sTableHead, pCol())
      mVSP.DrawLine mVSP.MarginLeft, dblLastY, mVSP.MarginLeft, mVSP.currentY
      mVSP.DrawLine mVSP.MarginLeft + m_LWidth, dblLastY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
   
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function Get_Return_Value_Name(ByVal pName As String, ByVal pValue As String) As String
On Error GoTo ErrHandle
Dim sValue As String
   sValue = Trim$(pValue)
   
   Select Case pName
   
      'REQ_TYPE
      Case "REQ_TYPE"
         'R,S
         If (sValue = gFlagForRepair.Repair) Or (sValue = gFlagForRepair.Stock) Then
            Get_Return_Value_Name = "จัดซื้อ"
         'P
         ElseIf (sValue = gFlagForRepair.Private) Then
            Get_Return_Value_Name = "จัดจ้าง"
         Else
            Get_Return_Value_Name = ""
         End If
         
      'PROCURE_METHOD
      Case "PROCURE_METHOD"
         If (sValue = "D") Then
            Get_Return_Value_Name = "ตกลงราคา"
         ElseIf (sValue = "Q") Then
            Get_Return_Value_Name = "สอบราคา"
         ElseIf (sValue = "S") Then
            Get_Return_Value_Name = "กรณีพิเศษ"
         ElseIf (sValue = "P") Then
            Get_Return_Value_Name = "ประกวดราคาด้วยวิธีการทางอิเล็กทรอนิกส์"
         Else
            Get_Return_Value_Name = ""
         End If
      'ELSE
      Case Else
         Get_Return_Value_Name = pValue
         
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Return_Value_Name")
   Err.Raise gErrhandler.LastErrNo, "SASDGetValue_Array", gErrhandler.LastErrMsg
End Function

Private Function CheckBoxYesNO(pData As String) As String
On Error GoTo ErrHandle
   
   If pData = "Y" Then
      CheckBoxYesNO = BOXCHECKYES
   Else
      CheckBoxYesNO = BOXCHECKNO
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckBoxYesNO")
   Err.Raise gErrhandler.LastErrNo, "CheckBoxYesNO", gErrhandler.LastErrMsg
End Function

Private Function CDbl_EX(strTEMP As String) As Double
On Error GoTo ErrHandle
   
   If Trim$(strTEMP) = "" Then
      CDbl_EX = "0"
      GoTo BEFORE_EXIT
   End If
   
   CDbl_EX = CDbl(strTEMP)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CDbl_EX")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
