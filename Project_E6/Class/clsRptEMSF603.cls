VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF603"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements ClsReport
Private Const MODULE_NAME = "clsRptEMSF603"
Private Const SCREEN_ID = "EMSF603"
Private Const TITLE_NAME = "แบบ พ.1-28"   '"แบบ พ.1-28"
Private Const TITLE_NAME2 = "กรมทางหลวง"
Private Const TITLE_NAME3 = "ใบสั่งซื้อ / ใบสั่งจ้าง"
Private Const C_ORIENTATION = orPortrait
Private Const MAX_DOC_NO_LEN = 230
Private Const C_HEAD_FILE_FORMAT As String = "<100" & VSP_NEW_LINE
Private Const COLUMN_FORMAT  As String = "^6|^6|^8|^58|^22" & VSP_NEW_LINE
Private Const COLUMN_FORMAT1  As String = "^6|^6|^8|^58|^10|^12" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "^6|>6|<8|<58|>10|>12" & VSP_NEW_LINE

Private Const CONST_COL_COUNT_ARR1 = 6
Private Const CONST_NO = 0
Private Const CONST_QUANTITY = 1
Private Const CONST_UNIT_SHORT_NAME = 2
Private Const CONST_PART_CODE = 3
Private Const CONST_PART_NAME = 4
Private Const CONST_PRICE = 5

Private CONST_F128_NO As String
Private CONST_F128_DATE As String
Private CONST_REQ_TYPE As String
Private CONST_SUPPLIER_ID As String
Private CONST_SUPPLIER_CODE As String
Private CONST_SUPPLIER_NAME As String
Private CONST_ADDRESS As String
Private CONST_F128_ID As String
Private CONST_F101_NO As String
Private CONST_ORG_ID As String
Private CONST_ORG_CODE As String
Private CONST_ORG_NAME As String
Private CONST_ORG_ADDRESS As String
Private CONST_AUTH_NAME As String
Private CONST_AUTH_POS As String
Private CONST_CONSIGN_LOC As String
Private CONST_CONSIGN_PERIOD As String
Private CONST_CONSIGN_PERIOD_TYPE As String
Private CONST_FINE_PERCENT As String
Private CONST_FINE_PERDAY As String
Private CONST_DESCRIPTION As String
Private CONST_UNIT As String
Private CONST_SUM As String
Private CONST_DESC1 As String
Private CONST_DESC2 As String
Private CONST_REMARK1 As String
Private CONST_REMARK2 As String
Private CONST_REMARK3 As String
Private CONST_REMARK4 As String
Private CONST_REMARK5 As String
Private CONST_VAT_RATE As Double
Private CONST_VAT_TYPE As String
Private CONST_TOT_AMOUNT As Double
Private CONST_TOT_NONVAT As Double
Private CONST_TOT_VAT As Double
Private TOT_QUANTITY As Double

Private Const SERVICE_COLUMN_COUNT = 6
Private Const SERVICE_CONST_QUANTITY = 0
Private Const SERVICE_CONST_UNIT = 1
Private Const SERVICE_CONST_DESCRIPTION = 2
Private Const SERVICE_CONST_PRICE = 3
Private Const SERVICE_CONST_NO = 4
Private Const SERVICE_CONST_DOC_NO = 5

Private Const ROW_PER_PAGE As Long = 36

Private Const mstrTOT_VAT_RATE As String = "V"
Private Const mstrNON_VAT_RATE As String = "N"
Private Const mstrEXCLUDE_VAT_RATE As String = "E"

Private ptot_recode As Long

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
Private docCount As Long
Private m_strHdrTables(5) As String
Private m_strFormats(5) As String
Private OldOrg_ID As String
Private oldORG_NAME As String
Private Image_pic As Image
Private mPic_width As String
Private mPic_height As String
Dim RowCount As Long
Dim rcode As Long
Dim pData() As String
Dim DocNo() As String
Dim mXX As Long
Dim mYY As Double
Dim OverRow As Boolean
Dim strPrint As String
Dim pCol() As Long
Dim strFormat As String
Dim allPage As Double
Dim n As Long
Dim m_bOneTimeCal As Boolean

Private mRefDocNo As String
Private bForceCase2 As Boolean
Private dSignatureY As Double
Private textSignatureHeight As Double
Private textFooterHeight As Double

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
      
      Call Print_Signature
      
      ' ======= Default Report Head  ================

      If OverRow = False Then
         .TextAlign = taRightTop
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 12
         .FontBold = G_FONTBOLDDETAIL
         .Text = TITLE_NAME & vbCrLf
         .Text = "เริ่มใช้ 9 ก.พ. 41" & vbCrLf
      
      Else
             .TextAlign = taCenterTop
             .FontName = G_FONTNAMEDETAIL
             .FontSize = G_FONTSIZEDETAIL
             .FontBold = G_FONTBOLDDETAIL
             If gCurrReq_Type <> gFlagForRepair.Private Then
                   .Text = "รายละเอียดแสดงชนิดและจำนวนสิ่งของที่ต้องการแนบ ใบสั่งซื้อตกลงการจัดซื้อพัสดุ" & vbCrLf
             Else
                   .Text = "รายละเอียดแสดงชนิดและจำนวนสิ่งของที่ต้องการแนบ ใบสั่งจ้างตกลงการจัดซื้อพัสดุ" & vbCrLf
            End If
            
            .TextAlign = taLeftTop
            
            If mParam("PRINT_DATE") = "Y" Then
                .Text = "เลขที่   " & CONST_F128_NO & "    ลงวันที่   " & ThaiLongDate(CONST_F128_DATE) & vbCrLf
            Else
                .Text = "เลขที่   " & CONST_F128_NO & "    ลงวันที่   " & vbCrLf
            End If
            
            .TextAlign = taLeftTop
            .Text = "ใบเบิกเลขที่ " & mRefDocNo & vbCrLf
            Call PrintHeader
            n = n + 1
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

   Dim sData As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long
   GetData = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "F128_NO", mParam("F128_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", mParam("BUDGET_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_GetF128", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   '   Output Data
   
   CONST_F128_ID = gSASc.SASDGetValue(rcode, "F128_ID")
   CONST_F101_NO = gSASc.SASDGetValue(rcode, "F101_NO")
   CONST_ORG_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
   CONST_ORG_CODE = gSASc.SASDGetValue(rcode, "ORG_CODE")
   CONST_ORG_NAME = gSASc.SASDGetValue(rcode, "ORG_NAME")
   CONST_ORG_ADDRESS = GetAddress(gSASc, rcode, ABBR_ADDRESS)
   CONST_F128_NO = gSASc.SASDGetValue(rcode, "F128_NO")
   CONST_F128_DATE = gSASc.SASDGetValue(rcode, "F128_DATE")
   CONST_REQ_TYPE = gSASc.SASDGetValue(rcode, "REQ_TYPE")
   gCurrReq_Type = CONST_REQ_TYPE
   CONST_AUTH_NAME = gSASc.SASDGetValue(rcode, "AUTH_NAME")
   CONST_AUTH_POS = gSASc.SASDGetValue(rcode, "AUTH_POS")
   CONST_CONSIGN_LOC = gSASc.SASDGetValue(rcode, "CONSIGN_LOC")
   CONST_CONSIGN_PERIOD = gSASc.SASDGetValue(rcode, "CONSIGN_PERIOD")
   CONST_CONSIGN_PERIOD_TYPE = gSASc.SASDGetValue(rcode, "CONSIGN_PERIOD_TYPE")
   CONST_FINE_PERCENT = gSASc.SASDGetValue(rcode, "FINE_PERCENT")
   CONST_FINE_PERDAY = gSASc.SASDGetValue(rcode, "FINE_PERDAY")
   CONST_SUPPLIER_CODE = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE")
   CONST_SUPPLIER_NAME = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME")
   CONST_ADDRESS = gSASc.SASDGetValue(rcode, "ADDRESS")
   CONST_TOT_AMOUNT = gSASc.SASDGetValue(rcode, "TOT_AMOUNT")
   CONST_TOT_NONVAT = gSASc.SASDGetValue(rcode, "TOT_AMOUNT_NOVAT")
   CONST_TOT_VAT = gSASc.SASDGetValue(rcode, "VAT_AMOUNT")
   CONST_VAT_RATE = gSASc.SASDGetValue(rcode, "VAT_RATE")
   CONST_VAT_TYPE = gSASc.SASDGetValue(rcode, "VAT_TYPE")
   CONST_DESC1 = gSASc.SASDGetValue(rcode, "DESC1")
   CONST_DESC2 = gSASc.SASDGetValue(rcode, "DESC2")
   docCount = gSASc.SASDGetValue(rcode, "REF_DOC_NO_COUNT")
   ptot_recode = 5 '8
   If CONST_DESC1 <> "" Then
      ptot_recode = ptot_recode + 1
   End If
   If CONST_DESC2 <> "" Then
      ptot_recode = ptot_recode + 1
   End If
   CONST_REMARK1 = gSASc.SASDGetValue(rcode, "REMARK1")
   CONST_REMARK2 = gSASc.SASDGetValue(rcode, "REMARK2")
   CONST_REMARK3 = gSASc.SASDGetValue(rcode, "REMARK3")
   CONST_REMARK4 = gSASc.SASDGetValue(rcode, "REMARK4")
   CONST_REMARK5 = gSASc.SASDGetValue(rcode, "REMARK5")
   If CONST_REMARK1 <> "" Then
      ptot_recode = ptot_recode + 1
   End If
   If CONST_REMARK2 <> "" Then
      ptot_recode = ptot_recode + 1
   End If
   If CONST_REMARK3 <> "" Then
      ptot_recode = ptot_recode + 1
   End If
   If CONST_REMARK4 <> "" Then
      ptot_recode = ptot_recode + 1
   End If
    If CONST_REMARK5 <> "" Then
      ptot_recode = ptot_recode + 1
   End If
      
   'OUTPUT RELATION
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)
      
   Set mCgrdArray = New CgrdArray
   TOT_QUANTITY = 0
   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
      mCgrdArray.init (CONST_COL_COUNT_ARR1)
      mCgrdArray.Clear
      ReDim pData(0 To CONST_COL_COUNT_ARR1 - 1) As String
         
      For i = 0 To RowCount - 1
   
         pData(CONST_NO) = gSASc.SASDGetValue(rcode, "F128_ORDER_N" & "[" & i & "]")
        
         pData(CONST_QUANTITY) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]") 'QUANTITY
         pData(CONST_UNIT_SHORT_NAME) = gSASc.SASDGetValue(rcode, "UNIT_SHORT_NAME" & "[" & i & "]") 'UNIT_SHORT_NAME
         pData(CONST_PART_CODE) = gSASc.SASDGetValue(rcode, "PART_CODE" & "[" & i & "]")
         pData(CONST_PART_NAME) = gSASc.SASDGetValue(rcode, "PART_NAME" & "[" & i & "]") 'PART_NAME
         pData(CONST_PRICE) = Format_Number(gSASc.SASDGetValue(rcode, "PRICE" & "[" & i & "]"), 2, True) 'PRICE
         TOT_QUANTITY = TOT_QUANTITY + pData(CONST_QUANTITY)
                    
         mCgrdArray.Add pData
   
      Next i
      
      'SERVICE
   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
      mCgrdArray.init (SERVICE_COLUMN_COUNT)
      mCgrdArray.Clear
      ReDim pData(0 To SERVICE_COLUMN_COUNT - 1) As String

      For i = 0 To RowCount - 1
   
         pData(SERVICE_CONST_NO) = gSASc.SASDGetValue(rcode, "F128_ORDER_N" & "[" & i & "]")
         pData(SERVICE_CONST_QUANTITY) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]") 'QUANTITY
         pData(SERVICE_CONST_UNIT) = gSASc.SASDGetValue(rcode, "UNIT" & "[" & i & "]") 'UNIT
         pData(SERVICE_CONST_DESCRIPTION) = gSASc.SASDGetValue(rcode, "DESCRIPTION" & "[" & i & "]") 'DESCRIPTION
         pData(SERVICE_CONST_PRICE) = Format_Number(gSASc.SASDGetValue(rcode, "PRICE" & "[" & i & "]"), 2, True) 'PRICE
            
         TOT_QUANTITY = TOT_QUANTITY + pData(SERVICE_CONST_QUANTITY)
         mCgrdArray.Add pData
   
      Next i
         
   End If
   
   ReDim DocNo(0 To docCount)
   
   For i = 0 To docCount - 1
      DocNo(i) = gSASc.SASDGetValue(rcode, "REF_DOC_NO" & "[" & i & "]")
   Next i
   mRefDocNo = genDocNo
   
   GetData = True

BEFORE_EXIT:
   
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function genDocNo() As String
   '''    genDocNo = CONST_F101_NO
   Dim i As Long
   Dim isOverFlow As Boolean
    
   genDocNo = ""
   If docCount > 0 Then
      For i = 0 To docCount - 1
         If Len(genDocNo) + Len(DocNo(i)) > MAX_DOC_NO_LEN Then
            isOverFlow = True
            Exit For
         End If
        
         If Len(Trim$(genDocNo)) > 0 Then
            genDocNo = genDocNo & ", " & DocNo(i)
         Else
            genDocNo = DocNo(i)
         End If
      Next i
   End If
   If isOverFlow Then
      genDocNo = genDocNo & ", ..."
   End If
End Function

Private Function Operate(Errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim strType As String
   
   Operate = False
   
   With mVSP
      If Not GetData(Errcode) Then GoTo BEFORE_EXIT
      .MarginTop = 550
      .MarginBottom = 1000
      .MarginLeft = 550
      .MarginRight = 550
      .Orientation = C_ORIENTATION
      m_PWidth = mVSP.PageWidth
      m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight

      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      '/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)

      '=== Cal Footer Height ===
      Call Print_sum_Total(True, textFooterHeight)
      textFooterHeight = textFooterHeight + textSignatureHeight
      '=====================
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 16
      .FontBold = G_FONTBOLDDETAIL
            
      'row 1
      .TableBorder = tbNone
      strFormat = "^100 " & VSP_NEW_LINE
      .FontBold = True
      Call .AddTable(strFormat, "", TITLE_NAME2 & "|", pCol)
      .FontBold = False
      .FontSize = 12
      .TextAlign = taLeftMiddle
      .Text = "เลขที่  " & CONST_F128_NO
      .TextAlign = taCenterMiddle
      .Text = TITLE_NAME3
      .TextAlign = taRightMiddle
      .Text = "หน่วยงาน " & CONST_ORG_NAME & vbCrLf
      '/*line ขีดฆ่าตัวหนังสือ   ซื้อ / จ้าง
      If gCurrReq_Type <> gFlagForRepair.Private Then
         .DrawLine .MarginLeft + 5450, .currentY - 180, .MarginLeft + 6050, .currentY - 180
      Else
         .DrawLine .MarginLeft + 4750, .currentY - 180, .MarginLeft + 5330, .currentY - 180
      End If
      '*/
      strFormat = "<54|>47 " & VSP_NEW_LINE
      If mParam("PRINT_DATE") = "Y" Then
           strPrint = "วันที่  " & ThaiLongDate(CONST_F128_DATE) & "|" & CONST_ORG_ADDRESS & "" & VSP_NEW_LINE
      Else
           strPrint = "วันที่  |" & CONST_ORG_ADDRESS & "" & VSP_NEW_LINE
      End If
      Call .AddTable(strFormat, "", strPrint, pCol)
      
      strFormat = "<42|<58 " & VSP_NEW_LINE
      strPrint = "ถึง" & Space$(2) & CONST_SUPPLIER_NAME & "|" & "ที่อยู่  " & CONST_ADDRESS & "|"
      Call .AddTable(strFormat, "", strPrint, pCol)
     
      strFormat = "<100 " & VSP_NEW_LINE
      strPrint = "อ้างถึง  " & CONST_F101_NO & "|"  ' CONST_F101_NO & "|"
      Call .AddTable(strFormat, "", strPrint, pCol)
      
      strFormat = "<54|<47 " & VSP_NEW_LINE
      strPrint = Space$(6) & "กรมทางหลวงโดย  " & CONST_AUTH_NAME & "|" & "ตำแหน่ง  " & CONST_AUTH_POS
      Call .AddTable(strFormat, "", strPrint, pCol, , , , , False)

      strFormat = "<100 " & VSP_NEW_LINE
      strPrint = "ตกลงซื้อ / จ้าง จากท่านซึ่งเป็นราคารวมภาษีมูลค่าเพิ่ม ตลอดจนภาษีอากรอื่น ๆ และค่าใช้จ่ายทั้งปวงแล้ว ตามรายการดังต่อไปนี้" & "|"
      Call .AddTable(strFormat, "", strPrint, pCol)
      '/*line ขีดฆ่าตัวหนังสือ   ซื้อ / จ้าง
      If gCurrReq_Type <> gFlagForRepair.Private Then
         .DrawLine .MarginLeft + 730, .currentY - 180, .MarginLeft + 1030, .currentY - 180
      Else
         .DrawLine .MarginLeft + 420, .currentY - 180, .MarginLeft + 640, .currentY - 180
      End If
      '*/
      
      .FontSize = 14
      
      Call PrintHeader
      mYY = .currentY
      .TableBorder = tbBoxRows  'new
      .TextAlign = taLeftMiddle
      strFormat = "<100" & VSP_NEW_LINE
      If CONST_DESC1 <> "" Then
         Call .AddTable(DETAIL_FORMAT, "", "|||" & CONST_DESC1 & "||" & "" & VSP_NEW_LINE, pCol(), , , , , False)
      End If
      
      '===================detail=========================
      If Not bForceCase2 Then
         If CONST_DESC2 <> "" Then
            Call .AddTable(DETAIL_FORMAT, "", "|||" & CONST_DESC2 & "||" & "" & VSP_NEW_LINE, pCol(), , , , , False)
         End If
         Call Print_Sub_DDtail
         Call Print_Law_U_Buy
         
         If .currentY > dSignatureY Or .CurrentPage > 1 Then
            bForceCase2 = True
            .EndDoc
            GoTo BEFORE_EXIT
         End If
      Else
         Call .AddTable(DETAIL_FORMAT, "", "|||" & CONST_DESC2 & " ดังรายละเอียดแนบ" & "||" & "" & VSP_NEW_LINE, pCol(), , , , , False)
         Call Print_Law_U_Buy
         OverRow = True
         .NewPage
         mYY = .currentY
         .TableBorder = tbAll
         Call Print_Sub_DDtail
         Call Print_sum_Total
      End If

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

Private Sub PrintHeader()
   On Error GoTo ErrHandle

   Dim dblLastY As Double
   Dim lpos() As Long
   Dim tbdTemp As TableBorderSettings
   Dim sTableHead As String
   Dim i As Long
   Dim Y2Y As Double
   If Not mblnPrintHeader Then Exit Sub
         
   mVSP.FontSize = 12
   dblLastY = mVSP.currentY
   Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT, 1, 5)
   mVSP.TableBorder = tbNone
   m_strFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos(), VSP_NEW_LINE)
   sTableHead = "||||ราคา" & VSP_NEW_LINE
   Call mVSP.AddTable(m_strFormats(1), "", sTableHead, pCol())
   Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT, 5, 5)
   m_strFormats(2) = VSP_CalTable(COLUMN_FORMAT1, m_LWidth, lpos(), VSP_NEW_LINE)
   Y2Y = mVSP.currentY
   sTableHead = "ลำดับที่|จำนวน|หน่วยนับ |รายการ|หน่วยละ|รวม" & VSP_NEW_LINE
   Call mVSP.AddTable(m_strFormats(2), "", sTableHead, pCol())
   Call DrawLineVerticalSpecial(mVSP, pCol, COLUMN_FORMAT1, 6, Y2Y, mVSP.currentY)
   Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT1, 1, 6)
   For i = 1 To 5
      Call DrawLineVerticalSpecial(mVSP, pCol, COLUMN_FORMAT, i, dblLastY, mVSP.currentY)
   Next i
   mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, dblLastY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub Print_Signature()
   On Error GoTo ErrHandle

   Dim yy As String
   Dim Num_Space As Long
   Dim strpos As String
   Dim Pos_Space As Long

   Num_Space = Round((57 - Len(CONST_AUTH_NAME)) / 2)
   Pos_Space = Round((54 - Len(CONST_AUTH_POS)) / 2)
   
   With mVSP
      yy = .currentY
      'mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom - 20
      'mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom - 100
      'mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom - 300
      .FontName = G_FONTNAMEDETAIL
      dSignatureY = mVSP.PageHeight - mVSP.MarginBottom - 640
      .currentY = dSignatureY
      
      .TextAlign = taLeftMiddle
      .Text = "(ลงนาม)...........................................................ผู้ซื้อ / ผู้ว่าจ้าง"
      .TextAlign = taRightMiddle
      .Text = "(ลงนาม)...............................................................ผู้ขาย / ผู้รับจ้าง" & vbCrLf
      '/*line ขีดฆ่าตัวหนังสือ   ซื้อ / จ้าง
      If gCurrReq_Type <> gFlagForRepair.Private Then
         .DrawLine .MarginLeft + 3200, .currentY - 180, .MarginLeft + 3740, .currentY - 180
         .DrawLine .MarginLeft + 10270, .currentY - 180, .MarginLeft + 10820, .currentY - 180
      Else
         .DrawLine .MarginLeft + 2770, .currentY - 180, .MarginLeft + 3080, .currentY - 180
         .DrawLine .MarginLeft + 9750, .currentY - 180, .MarginLeft + 10150, .currentY - 180
      End If
      '*/

      .TextAlign = taLeftMiddle
      If Num_Space < 0 Then Num_Space = 0
      .Text = Space$(Num_Space) & "( " & CONST_AUTH_NAME & " )"
      .TextAlign = taRightMiddle
      .Text = Space$(10) & "(..............................................................)" & Space$(22) & vbCrLf
      
      .TextAlign = taLeftMiddle
      If Pos_Space < 0 Then Pos_Space = 0
      .Text = Space$(Pos_Space + 2) & CONST_AUTH_POS
      
      '      If Len(CONST_AUTH_POS) Then
      '         strpos = "ตำแหน่ง" & CONST_AUTH_POS
      '         Num_Space = Round((59 - Len(strpos)) / 2)
      '         .Text = vbCrLf
      '         .TextAlign = taLeftMiddle
      '         .Text = Space$(Num_Space) & strpos
      '      End If
      
      textSignatureHeight = .currentY - dSignatureY
      
      .currentY = yy
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Signature")
   Err.Raise gErrhandler.LastErrNo, "Print_Signature", gErrhandler.LastErrMsg
End Sub

Private Function RenderRecord(lastRecord As Boolean, strFormat As String, strPrint As String, colsize() As Long, Optional blEnableThaiCut As Boolean = True, Optional blEnableCheckNewPage As Boolean = False) As Boolean
   On Error GoTo ErrHandle
   Dim dblTextHeight As Double
   
   If Not lastRecord Then
      Call mVSP.AddTable(DETAIL_FORMAT, "", strPrint, pCol(), , , , , False, True)
      If mVSP.PageHeight - mVSP.MarginBottom - mVSP.currentY <= textFooterHeight + 300 Then
         mVSP.NewPage
      End If
   Else
      Call CalTable(mVSP, pCol(), strFormat, strPrint, dblTextHeight)
      If mVSP.PageHeight - mVSP.MarginBottom - mVSP.currentY <= textFooterHeight + dblTextHeight + 300 Then
         mVSP.NewPage
      End If
      Call mVSP.AddTable(DETAIL_FORMAT, "", strPrint, pCol(), , , , , False, True)
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "NewPageFooter")
   Err.Raise gErrhandler.LastErrNo, "NewPageFooter", gErrhandler.LastErrMsg
End Function

Private Sub Cal_Vat()
   On Error GoTo ErrHandle
   
   '
   ''   If CONST_VAT_TYPE = mstrTOT_VAT_RATE Then
   ''      CONST_TOT_NONVAT = (100 * CONST_TOT_AMOUNT) / (100 + val(CONST_VAT_RATE))
   ''   ElseIf CONST_VAT_TYPE = mstrNON_VAT_RATE Then
   ''      'CONST_TOT_NONVAT = (100 * CONST_TOT_AMOUNT) / (100)
   ''      CONST_TOT_NONVAT = CDbl("0.00")
   ''   ElseIf CONST_VAT_TYPE = mstrEXCLUDE_VAT_RATE Then
   ''      'CONST_TOT_NONVAT = Format_Number(((CONST_TOT_AMOUNT * 100) / (100 + CONST_VAT_RATE)), 2, True)
   ''      CONST_TOT_NONVAT = (100 * CONST_TOT_AMOUNT) / (100)
   ''   End If
   '
   '   If CDbl(CONST_VAT_RATE) <= 0 Then
   '      'CONST_TOT_VAT = CDbl("0.00")
   '      'CONST_TOT_VAT = CONST_TOT_AMOUNT
   '      CONST_TOT_NONVAT = CONST_TOT_AMOUNT
   '   Else
   '
   '        If CONST_VAT_TYPE = mstrTOT_VAT_RATE Then
   '           'CONST_TOT_AMOUNT = CONST_TOT_AMOUNT
   '           CONST_TOT_NONVAT = (100 * CONST_TOT_AMOUNT) / (100 + CONST_VAT_RATE)
   '           CONST_TOT_VAT = CONST_TOT_AMOUNT - CONST_TOT_NONVAT
   '        ElseIf CONST_VAT_TYPE = mstrNON_VAT_RATE Then
   '           'CONST_TOT_AMOUNT = CONST_TOT_AMOUNT
   '           CONST_TOT_NONVAT = CDbl("0.00")
   '           CONST_TOT_VAT = CONST_TOT_AMOUNT - CONST_TOT_NONVAT
   '        ElseIf CONST_VAT_TYPE = mstrEXCLUDE_VAT_RATE Then
   '           If m_bOneTimeCal = False Then
   '               m_bOneTimeCal = True
   '               CONST_TOT_NONVAT = CONST_TOT_AMOUNT
   '               CONST_TOT_AMOUNT = ((100 + CONST_VAT_RATE) * CONST_TOT_AMOUNT) / 100
   '               CONST_TOT_VAT = CONST_TOT_AMOUNT - CONST_TOT_NONVAT
   '           End If
   '        End If
   '
   '   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Cal_Vat")
   Err.Raise gErrhandler.LastErrNo, "Cal_Vat", gErrhandler.LastErrMsg
End Sub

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

Private Sub Print_Sub_DDtail()
   On Error GoTo ErrHandle

   Const MARGIN_BOTTOM As Integer = 1000
   Dim Index As Long

   '         mVSP.TableBorder = tbAll
   If gCurrReq_Type <> gFlagForRepair.Private Then '"P"
      For Index = 1 To mCgrdArray.ItemCount
         strPrint = mCgrdArray(Index, CONST_NO) & "|" & _
            format(mCgrdArray(Index, CONST_QUANTITY), "#,##0") & "|" & _
            mCgrdArray(Index, CONST_UNIT_SHORT_NAME) & "|" & _
            mCgrdArray(Index, CONST_PART_CODE) & "  " & mCgrdArray(Index, CONST_PART_NAME) & "|" & _
            format(mCgrdArray(Index, CONST_PRICE), "#,##0.00") & "|" & _
            format(mCgrdArray(Index, CONST_QUANTITY) * mCgrdArray(Index, CONST_PRICE), "#,##0.00") & "" & VSP_NEW_LINE
         'Call mVSP.AddTable(DETAIL_FORMAT, "", strPrint, pCol(), , , , , False, True)
         Call RenderRecord(IIf(Index = mCgrdArray.ItemCount, True, False), DETAIL_FORMAT, strPrint, pCol(), False, True)
      Next Index
   Else
      For Index = 1 To mCgrdArray.ItemCount
         strPrint = mCgrdArray(Index, SERVICE_CONST_NO) & "|" & _
            format(mCgrdArray(Index, SERVICE_CONST_QUANTITY), "#,##0") & "|" & _
            mCgrdArray(Index, SERVICE_CONST_UNIT) & "|" & _
            mCgrdArray(Index, SERVICE_CONST_DESCRIPTION) & "|" & _
            format(mCgrdArray(Index, SERVICE_CONST_PRICE), "#,##0.00") & "|" & _
            format(mCgrdArray(Index, SERVICE_CONST_QUANTITY) * mCgrdArray(Index, SERVICE_CONST_PRICE), "#,##0.00") & "" & VSP_NEW_LINE
         'Call mVSP.AddTable(DETAIL_FORMAT, "", strPrint, pCol(), , , , , False, True)
         'Call NewPageFooter
         Call RenderRecord(IIf(Index = mCgrdArray.ItemCount, True, False), DETAIL_FORMAT, strPrint, pCol(), False, True)
      Next Index
   End If
   If (Index + ptot_recode) <= 16 Then
      For Index = 1 To (16 - (Index + ptot_recode))
         Call mVSP.AddTable(DETAIL_FORMAT, "", "|||||" & VSP_NEW_LINE, pCol())
      Next Index
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Sub_DDtail")
   Err.Raise gErrhandler.LastErrNo, "Print_Sub_DDtail", gErrhandler.LastErrMsg
End Sub

Private Sub Print_Law_U_Buy()
   On Error GoTo ErrHandle

   Dim strdayType As String
   With mVSP

      Call Print_sum_Total
      
      If CONST_REMARK1 <> "" Then
         Call .AddTable(DETAIL_FORMAT, "", "|||" & CONST_REMARK1 & "||" & "" & VSP_NEW_LINE, pCol(), , , , , False)
      End If
      If CONST_REMARK2 <> "" Then
         Call .AddTable(DETAIL_FORMAT, "", "|||" & CONST_REMARK2 & "||" & "" & VSP_NEW_LINE, pCol(), , , , , False)
      End If
      If CONST_REMARK3 <> "" Then
         Call .AddTable(DETAIL_FORMAT, "", "|||" & CONST_REMARK3 & "||" & "" & VSP_NEW_LINE, pCol(), , , , , False)
      End If
      If CONST_REMARK4 <> "" Then
         Call .AddTable(DETAIL_FORMAT, "", "|||" & CONST_REMARK4 & "||" & "" & VSP_NEW_LINE, pCol(), , , , , False)
      End If
      If CONST_REMARK5 <> "" Then
         Call .AddTable(DETAIL_FORMAT, "", "|||" & CONST_REMARK5 & "||" & "" & VSP_NEW_LINE, pCol(), , , , , False)
      End If
      
      Call Draw_line_Col
      
      If CONST_CONSIGN_PERIOD_TYPE = "W" Then
         strdayType = "วันทำการ"
      Else
         strdayType = "วัน"
      End If
      
      strFormat = "<100|" & VSP_NEW_LINE
      .Text = vbCrLf
      .FontSize = 12
      .TextAlign = taLeftTop
      .Text = "และมีข้อตกลงเกี่ยวกับการซื้อ / การจ้าง ไว้ต่อกันดังนี้" & vbCrLf
      '/*line ขีดฆ่าตัวหนังสือ   ซื้อ / จ้าง
      If gCurrReq_Type <> gFlagForRepair.Private Then
         .DrawLine .MarginLeft + 2000, .currentY - 180, .MarginLeft + 2500, .currentY - 180
      Else
         .DrawLine .MarginLeft + 1400, .currentY - 180, .MarginLeft + 1850, .currentY - 180
      End If
      '*/
      
      .Text = Space$(14) & "1. ผู้ขาย / ผู้รับจ้าง ตกลงจะส่งมอบสิ่งของให้แก่ทางกรมทางหลวง ณ " & CONST_CONSIGN_LOC & vbCrLf
      '/*line ขีดฆ่าตัวหนังสือ   ซื้อ / จ้าง
      If gCurrReq_Type <> gFlagForRepair.Private Then
         .DrawLine .MarginLeft + 1400, .currentY - 180, .MarginLeft + 1970, .currentY - 180
      Else
         .DrawLine .MarginLeft + 880, .currentY - 180, .MarginLeft + 1280, .currentY - 180
      End If
      '*/
      
      .Text = "ภายใน  " & val(CONST_CONSIGN_PERIOD) & Space$(2) & strdayType & "  นับตั้งแต่วันถัดจากวันรับใบสั่ง" & vbCrLf
      
      .Text = Space$(14) & "2. ถ้าผู้ขาย / ผู้รับจ้าง ไม่ส่งของหรือส่งของไม่ถูกต้องครบถ้วน  ตามรายการและหรือเวลาที่กำหนดไว้ตามใบสั่ง  กรมทางหลวงมีสิทธิบอกเลิกใบสั่งนี้ทั้งหมด" & vbCrLf
      '/*line ขีดฆ่าตัวหนังสือ   ซื้อ / จ้าง
      If gCurrReq_Type <> gFlagForRepair.Private Then
         .DrawLine .MarginLeft + 1580, .currentY - 180, .MarginLeft + 2130, .currentY - 180
      Else
         .DrawLine .MarginLeft + 900, .currentY - 180, .MarginLeft + 1450, .currentY - 180
      End If
      '*/

      .Text = "หรือแต่บางส่วนได้และผู้ขาย / ผู้รับจ้าง ยินยอมรับผิดชอบใช้ค่าเสียหายอันเกิดจากการที่ผู้ขาย / ผู้รับจ้าง ผิดข้อตกลงตามใบสั่งและหรือราคาที่เพิ่มขึ้นจากราคาที่กำหนด" & vbCrLf
      '/*line ขีดฆ่าตัวหนังสือ   ซื้อ / จ้าง
      If gCurrReq_Type <> gFlagForRepair.Private Then
         .DrawLine .MarginLeft + 1900, .currentY - 180, .MarginLeft + 2450, .currentY - 180
         .DrawLine .MarginLeft + 5950, .currentY - 180, .MarginLeft + 6500, .currentY - 180
      Else
         .DrawLine .MarginLeft + 1400, .currentY - 180, .MarginLeft + 1750, .currentY - 180
         .DrawLine .MarginLeft + 5450, .currentY - 180, .MarginLeft + 5820, .currentY - 180
      End If
      '*/
      
      .Text = "ไว้ในข้อตกลงนี้  เนื่องจากการซื้อ / การจ้าง ใหม่ให้แก่กรมทางหลวงโดยสิ้นเชิง" & vbCrLf
      '/*line ขีดฆ่าตัวหนังสือ   ซื้อ / จ้าง
      If gCurrReq_Type <> gFlagForRepair.Private Then
         .DrawLine .MarginLeft + 2180, .currentY - 180, .MarginLeft + 2700, .currentY - 180
      Else
         .DrawLine .MarginLeft + 1620, .currentY - 180, .MarginLeft + 2050, .currentY - 180
      End If
      '*/

      .Text = Space$(14) & "3. ในกรณีผู้ขาย / ผู้รับจ้าง ส่งของล่วงพ้นกำหนดก็ดี หรือกรมทางหลวงใช้สิทธิบอกเลิกใบสั่ง เมื่อพ้นกำหนดเวลาส่งของแล้วก็ดี ผู้ขาย / ผู้รับจ้าง ยินยอมให้" & vbCrLf
      '/*line ขีดฆ่าตัวหนังสือ   ซื้อ / จ้าง
      If gCurrReq_Type <> gFlagForRepair.Private Then
         .DrawLine .MarginLeft + 1870, .currentY - 180, .MarginLeft + 2450, .currentY - 180
         .DrawLine .MarginLeft + 9100, .currentY - 180, .MarginLeft + 9650, .currentY - 180
      Else
         .DrawLine .MarginLeft + 1370, .currentY - 180, .MarginLeft + 1730, .currentY - 180
         .DrawLine .MarginLeft + 8590, .currentY - 180, .MarginLeft + 8980, .currentY - 180
      End If
      '*/
      
      .Text = "กรมทางหลวงปรับเป็นรายวัน ดังต่อไปนี้" & vbCrLf
      
      If gCurrReq_Type = gFlagForRepair.Private Then '"P" Then
         .Text = Space$(18) & "3.1  การซื้อ  ในอัตราร้อยละ " & "-" & " ของราคาสิ่งของที่ยังไม่ได้รับมอบ" & vbCrLf
         
         .Text = Space$(18) & "3.2  การจ้าง ในอัตราร้อยละ " & format(CONST_FINE_PERDAY, "#,##0.00") & " ของค่างาน / ร้อยละ" & format(CONST_FINE_PERCENT, "#0.00") & "ของค่างานที่ยังไม่ได้รับมอบ  แต่ต้อง ไม่ต่ำกว่า วันละ 100 บาท" & vbCrLf
         
      Else
         .Text = Space$(18) & "3.1  การซื้อ  ในอัตราร้อยละ " & format(CONST_FINE_PERCENT, "#0.00") & " ของราคาสิ่งของที่ยังไม่ได้รับมอบ" & vbCrLf
         
         .Text = Space$(18) & "3.2  การจ้าง ในอัตราร้อยละ " & " -- " & " ของค่างาน / ร้อยละ -- ของค่างานที่ยังไม่ได้รับมอบ  แต่ต้อง ไม่ต่ำกว่า วันละ 100 บาท" & vbCrLf
         
      End If
      
      .Text = "ทั้งนี้นับตั้งแต่วันถัดจากวันครบกำหนดจนถึงวันที่ผู้ขาย / ผู้รับจ้าง ได้นำสิ่งของมาส่งให้แก่กรมทางหลวงจนถูกต้องครบถ้วนและหรือจนถึงวันที่กรมทางหลวงบอกเลิกใบสั่ง" & vbCrLf
      '/*line ขีดฆ่าตัวหนังสือ   ซื้อ / จ้าง
      If gCurrReq_Type <> gFlagForRepair.Private Then
         .DrawLine .MarginLeft + 3500, .currentY - 180, .MarginLeft + 4050, .currentY - 180
      Else
         .DrawLine .MarginLeft + 3000, .currentY - 180, .MarginLeft + 3380, .currentY - 180
      End If
      '*/
      
      .Text = Space$(14) & "4.  ใบสั่งซื้อ / ใบสั่งจ้าง นี้ทำขึ้นสองฉบับ มีข้อความตรงกัน ผู้ซื้อ / ผู้ว่าจ้าง เก็บไว้ 1 ฉบับ และผู้ขาย / ผู้รับจ้าง เก็บไว้ 1 ฉบับ" & vbCrLf
      '/*line ขีดฆ่าตัวหนังสือ   ซื้อ / จ้าง
      If gCurrReq_Type <> gFlagForRepair.Private Then
         .DrawLine .MarginLeft + 1630, .currentY - 180, .MarginLeft + 2200, .currentY - 180
         .DrawLine .MarginLeft + 4880, .currentY - 180, .MarginLeft + 5400, .currentY - 180
         .DrawLine .MarginLeft + 7120, .currentY - 180, .MarginLeft + 7670, .currentY - 180
      Else
         .DrawLine .MarginLeft + 950, .currentY - 180, .MarginLeft + 1480, .currentY - 180
         .DrawLine .MarginLeft + 4420, .currentY - 180, .MarginLeft + 4730, .currentY - 180
         .DrawLine .MarginLeft + 6600, .currentY - 180, .MarginLeft + 6980, .currentY - 180
      End If
      '*/

      .FreeLine
      .TableBorder = tbNone
      strFormat = "<60|<40 " & VSP_NEW_LINE
      strPrint = "|" & "ได้รับใบสั่งวันที่.............................................................." & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint, pCol)
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Law_U_Buy")
   Err.Raise gErrhandler.LastErrNo, "Print_Law_U_Buy", gErrhandler.LastErrMsg
End Sub

Private Sub Print_sum_Total(Optional calTableOnly As Boolean = False, Optional textHeight As Double)
   On Error GoTo ErrHandle
   Dim dblTextHeight As Double
   Dim TOT_STR As String
   
   dblTextHeight = 0
   
   Call Cal_Vat
   strFormat = "^6|^6|^8|>58|>10|>12" & VSP_NEW_LINE
   TOT_STR = format(CONST_TOT_AMOUNT, "###0.00")
   
   strPrint = "|||" & " รวมเป็นเงินทั้งสิ้น " & "||" & format(CONST_TOT_AMOUNT, "#,##0.00") & "" & VSP_NEW_LINE
   If calTableOnly Then
      Call CalTable(mVSP, pCol(), strFormat, strPrint, dblTextHeight)
   Else
      Call mVSP.AddTable(strFormat, "", strPrint, pCol(), , , , , False, True)
   End If
   
   strPrint = "|||ราคาสินค้า||" & format(CONST_TOT_NONVAT, "#,##0.00") & "" & VSP_NEW_LINE
   If calTableOnly Then
      Call CalTable(mVSP, pCol(), strFormat, strPrint, dblTextHeight)
   Else
      Call mVSP.AddTable(strFormat, "", strPrint, pCol())
   End If
   
   If CONST_VAT_TYPE = mstrNON_VAT_RATE Then
      strPrint = "|||ภาษีมูลค่าเพิ่ม " & "0" & " % " & "||" & format(CONST_TOT_VAT, "#,##0.00") & "" & VSP_NEW_LINE
      If calTableOnly Then
         Call CalTable(mVSP, pCol(), strFormat, strPrint, dblTextHeight)
      Else
         Call mVSP.AddTable(strFormat, "", strPrint, pCol())
      End If
   Else
      strPrint = "|||ภาษีมูลค่าเพิ่ม " & val(CONST_VAT_RATE) & " % " & "||" & format(CONST_TOT_VAT, "#,##0.00") & "" & VSP_NEW_LINE
      If calTableOnly Then
         Call CalTable(mVSP, pCol(), strFormat, strPrint, dblTextHeight)
      Else
         Call mVSP.AddTable(strFormat, "", strPrint, pCol())
      End If
   End If
   
   strPrint = "|||" & "รวมทั้งสิ้น   " & format(mCgrdArray.ItemCount, "#,##0") & "   รายการ  จำนวน   " & format(TOT_QUANTITY, "#,##0") & "   หน่วย              รวมเป็นเงินทั้งสิ้น " & "||" & format(CONST_TOT_AMOUNT, "#,##0.00") & "" & VSP_NEW_LINE
   If calTableOnly Then
      Call CalTable(mVSP, pCol(), strFormat, strPrint, dblTextHeight)
   Else
      Call mVSP.AddTable(strFormat, "", strPrint, pCol(), , , , , False, True)
   End If
   
   strPrint = "|||(" & ConvertBathtoString(val(TOT_STR)) & ")||" & VSP_NEW_LINE
   If calTableOnly Then
      Call CalTable(mVSP, pCol(), strFormat, strPrint, dblTextHeight)
   Else
      mVSP.StartTable
      Call mVSP.AddTable(strFormat, "", strPrint, pCol(), , , , , , True)
      Call mVSP.TableCell(True, tcFontBold, 1, 4)
      mVSP.EndTable
   End If
   
   textHeight = dblTextHeight
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_sum_Total")
   Err.Raise gErrhandler.LastErrNo, "Print_sum_Total", gErrhandler.LastErrMsg
End Sub

'Private Sub Print_sum_Total()
'   On Error GoTo ErrHandle
'
'   Dim TOT_STR As String
'   Call Cal_Vat
'   strformat = "^6|^6|^8|>58|>10|>12" & VSP_NEW_LINE
'   TOT_STR = Format(CONST_TOT_AMOUNT, "###0.00")
'
'   Call mVSP.AddTable(strformat, "", "|||" & " รวมเป็นเงินทั้งสิ้น " & "||" & Format(CONST_TOT_AMOUNT, "#,##0.00") & "" & VSP_NEW_LINE, pCol(), , , , , False, True)
'   Call mVSP.AddTable(strformat, "", "|||ราคาสินค้า||" & Format(CONST_TOT_NONVAT, "#,##0.00") & "" & VSP_NEW_LINE, pCol())
'
'   If CONST_VAT_TYPE = mstrNON_VAT_RATE Then
'      Call mVSP.AddTable(strformat, "", "|||ภาษีมูลค่าเพิ่ม " & "0" & " % " & "||" & Format(CONST_TOT_VAT, "#,##0.00") & "" & VSP_NEW_LINE, pCol())
'   Else
'      Call mVSP.AddTable(strformat, "", "|||ภาษีมูลค่าเพิ่ม " & val(CONST_VAT_RATE) & " % " & "||" & Format(CONST_TOT_VAT, "#,##0.00") & "" & VSP_NEW_LINE, pCol())
'   End If
'   Call mVSP.AddTable(strformat, "", "|||" & "รวมทั้งสิ้น   " & Format(mCgrdArray.ItemCount, "#,##0") & "   รายการ  จำนวน   " & Format(TOT_QUANTITY, "#,##0") & "   หน่วย              รวมเป็นเงินทั้งสิ้น " & "||" & Format(CONST_TOT_AMOUNT, "#,##0.00") & "" & VSP_NEW_LINE, pCol(), , , , , False, True)
'
'   mVSP.StartTable
'   Call mVSP.AddTable(strformat, "", "|||(" & ConvertBathtoString(val(TOT_STR)) & ")||" & VSP_NEW_LINE, pCol(), , , , , , True)
'   Call mVSP.TableCell(True, tcFontBold, 1, 4)
'   mVSP.EndTable
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "Print_sum_Total")
'   Err.Raise gErrhandler.LastErrNo, "Print_sum_Total", gErrhandler.LastErrMsg
'End Sub

Private Sub Draw_line_Col()
   On Error GoTo ErrHandle
   
   With mVSP
      
      Call .DrawLine(.MarginLeft + (6 / 100 * m_LWidth), mYY, .MarginLeft + (6 / 100 * m_LWidth), .currentY)
      Call DrawLineVerticalSpecial(mVSP, pCol, DETAIL_FORMAT, 1, .currentY, mYY)
      Call DrawLineVerticalSpecial(mVSP, pCol, DETAIL_FORMAT, 2, .currentY, mYY)
      Call DrawLineVerticalSpecial(mVSP, pCol, DETAIL_FORMAT, 3, .currentY, mYY)
      Call DrawLineVerticalSpecial(mVSP, pCol, DETAIL_FORMAT, 4, .currentY, mYY)
      Call DrawLineVerticalSpecial(mVSP, pCol, DETAIL_FORMAT, 5, .currentY, mYY)
      Call DrawLineVerticalSpecial(mVSP, pCol, DETAIL_FORMAT, 6, .currentY, mYY)
      
      '      Call .DrawLine(.MarginLeft + (18 / 100 * m_LWidth), mYY, .MarginLeft + (18 / 100 * m_LWidth), .currentY)
      '      Call .DrawLine(.MarginLeft + (28 / 100 * m_LWidth), mYY, .MarginLeft + (28 / 100 * m_LWidth), .currentY)
      '      Call .DrawLine(.MarginLeft + (78 / 100 * m_LWidth), mYY, .MarginLeft + (78 / 100 * m_LWidth), .currentY)
      '      Call .DrawLine(.MarginLeft + (88 / 100 * m_LWidth), mYY, .MarginLeft + (88 / 100 * m_LWidth), .currentY)
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Draw_line_Col")
   Err.Raise gErrhandler.LastErrNo, "Draw_line_Col", gErrhandler.LastErrMsg
End Sub

Private Sub Cal_Last_Page()
   Dim lngMax As Long
   Dim RowPerPage As Long

   lngMax = mCgrdArray.ItemCount
   RowPerPage = ROW_PER_PAGE
      
   If (lngMax Mod RowPerPage) = 0 Then
      allPage = lngMax / RowPerPage
   Else
      allPage = lngMax / RowPerPage
      If Right(format(allPage, "###.##"), 3) < 0.5 Then
         allPage = CLng(allPage + 1)
      End If
   End If
      
End Sub

