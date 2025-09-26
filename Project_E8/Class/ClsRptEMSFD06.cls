VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSFD06"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "ClsRptEMSFD06"

Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long

Private mOverleyY As Long
Private Const CONST_FORMAT_TABLE_HEAD2 = "  ^8|^24|^26|^20|^8|^15" & VSP_NEW_LINE '5 cols
Private Const CONST_FORMAT_TABLE_DETAIL2 = ">8|<24|<26|<20|>8|<15" & VSP_NEW_LINE '5 cols
Private Const CONST_FORMAT_TABLE_HEAD = "  ^6|^12|^15|^15|^7|^12|^12|^11" & VSP_NEW_LINE '7 cols
Private Const CONST_FORMAT_TABLE_DETAIL = "^6|<12|<15|<15|>7|>12|>12|<11" & VSP_NEW_LINE '7 cols
Private Const CONST_FORMAT_HEADER_REPORT = "<22|^48|>30" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<22|^56|>22" & VSP_NEW_LINE

Private Const CONST_FIX_Y_BOTTOM_LINE = 11906.4 '12302.4  'font 12
Private Const CONST_FIX_Y_COMMITTEE = 4060 '3664 '(font 14)   3564(font 12)

Private Const CONST_Y_DETAIL As String = "ยกเลิกขายทอดตลาด"
Private Const CONST_N_DETAIL As String = "ขายทอดตลาด"

Private Enum GCOL
   C_ORDER_NO = 0
   
   C_JN5_DOC_NO
   
   C_OFF_EQ_TYPE_NAME
   C_OFF_EQ_MAKE_NAME
   C_ASSET_OFF_EQ_NAME
   
   C_OFF_EQ_NO
   
   C_QUANTITY
   C_PRICE_MIN_DISP
   C_CURRENT_PRICE
   C_LAST_SALES_PRICE
   C_PRICE_SALES
   
   C_CANCEL_ANN_FLAG_DISP
   C_CANCEL_ANN_REASON_D

   '-----------------
   C_PRICE_MIN
   C_CANCEL_ANN_FLAG_D
   
   'Hidden Data
   C_JN5_D_ID
   C_OFF_DISPOSAL_D_ID
   C_JN5_ID
   C_JN5_ORG_ID
   C_JN5_ORG_CODE
   C_JN5_ORG_SUBCODE
   C_JN5_ORG_NAME
   C_JN5_BUDGET_TYPE
   C_JN5_DOC_DATE
   C_JN5_BUDGET_YEAR
   C_JN5_FLAG_YEARLY
   C_OFF_P126_ID
   
   C_OFF_EQ_TYPE_ID
   C_OFF_EQ_TYPE_CODE
   
   C_ASSET_OFF_EQ_ID
   C_ASSET_OFF_EQ_CODE
   
   C_OFF_EQ_ID
   C_OFF_EQ_PROPERTY
   C_OFF_EQ_MODEL
   C_OFF_EQ_SERIAL_NO
   
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME
   
   C_OFF_EQ_MAKE_ID
   C_OFF_EQ_MAKE_CODE
   
   C_UNIT_PRICE
   C_REMARK
   C_FIX_PRICE_FLAG
   C_DENY_FLAG

   C_COUNT
End Enum

'############# สำหรับ popup จน 5 #####################################
Private Enum JN5_COL
   C_CHECKBOX = 0
   
   C_BUDGET_YEAR
   C_DOC_NO
   C_DOC_DATE_DISP
   
   C_OFF_EQ_MAKE_CODE
   C_OFF_EQ_MAKE_NAME
   
   C_ASSET_OFF_EQ_CODE
   C_ASSET_OFF_EQ_NAME
   
   C_QUANTITY
   C_CURRENT_PRICE
   C_LAST_SALES_PRICE
   
   '#-------- Hidden Data ---1
   C_JN5_ID
   C_JN5_D_ID
   C_FLAG_DISPOSAL
   
   C_DOC_DATE

   C_OFF_EQ_ID
   C_OFF_EQ_NO

   C_OFF_EQ_TYPE_CODE
   C_OFF_EQ_TYPE_NAME
   
   C_COUNT
End Enum
 
Private mDocNo As String
Private mDocDate As String

Private mCommitteeMin1 As String
Private mCommitteeMin2 As String
Private mCommitteeMin3 As String
Private mPositionMin1 As String
Private mPositionMin2 As String
Private mPositionMin3 As String

Private mLastYofHeader As Double
Private mblPrintCommittee As Boolean

Private Sub Class_Initialize()
   On Error GoTo ErrHandle

   Set mPara = New Collection
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub ClearParam()
   On Error GoTo ErrHandle
   Dim i As Integer
   For i = 1 To mPara.count
      mPara.Remove 1
   Next i
   Set mPara = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
   Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
   On Error GoTo ErrHandle

   Call ClearParam
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
   On Error GoTo ErrHandle

   Call mPara.Add(Item, Key)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
   On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_CGridArray")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_CGridArray", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
   On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_clsReport_CGridArrayIndex")
   Err.Raise gErrhandler.LastErrNo, "PropLet_clsReport_CGridArrayIndex", gErrhandler.LastErrMsg
End Property

Private Sub clsReport_ClearParam()
   On Error GoTo ErrHandle
   Dim i As Long
   For i = 1 To mPara.count
      mPara.Remove (i)
   Next
   Set mPara = Nothing
   Set mPara = New Collection
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
   On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Previews(errcode As Long) As Boolean
   On Error GoTo ErrHandle

   If mVSP Is Nothing Then GoTo BEFORE_EXIT
   clsReport_Previews = preview_report(errcode)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
   On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
   On Error GoTo ErrHandle

   Set mVSP = RHS

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Sub mVSP_EndPage()
   On Error GoTo ErrHandle
   Dim i As Long
   
   If mPara("REPORT_CODE") = "EMSFD06" Then
      If mblPrintCommittee = True Then  'manual newpage

         For i = 1 To 9
            Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, i, mLastYofHeader, CONST_FIX_Y_BOTTOM_LINE)
         Next i
         mVSP.DrawLine mVSP.MarginLeft, CONST_FIX_Y_BOTTOM_LINE, mVSP.PageWidth - mVSP.MarginRight, CONST_FIX_Y_BOTTOM_LINE

      Else 'auto newpage
         For i = 1 To 9
            Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, i, mLastYofHeader, mVSP.PageHeight - mVSP.MarginBottom)
         Next i
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
   On Error GoTo ErrHandle

   Call PrintHeaderReport
   Call PrintHeaderTable

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub

Private Function preview_report(ByRef errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long
   Dim sData As String
   Dim pData() As String
   Dim i As Long
   Dim cls As clsPipeData

   Dim in_BUDGET_EQUIP_TYPE As String
   Dim in_Org_ID As String
   Dim in_DOC_NO As String
   Dim in_OFF_DISPOSAL_ID As String
   Dim in_SERVICE_OPTION As String
   Dim in_DISPOSAL_METHOD_ID As String
   Dim in_PROCESS_OPTION As String

   Dim out_OFF_EQ_MAKE_NAME As String
   Dim out_OFF_EQ_NAME As String
   Dim out_OFF_EQ_NO As String
   Dim out_QUANTITY As String
   Dim out_price As String
   Dim out_PRICE_MIN As String
   Dim out_DOC_DATE As String
   'Dim out_doc_no As String

   Dim ServiceName As String
   Dim blnEOF As Boolean
   Dim strprint As String

   preview_report = False

   in_BUDGET_EQUIP_TYPE = Trim$(mPara("BUDGET_EQUIP_TYPE"))
   in_Org_ID = Trim$(mPara("ORG_ID"))
   in_DOC_NO = Trim$(mPara("DOC_NO"))
   in_OFF_DISPOSAL_ID = Trim$(mPara("OFF_DISPOSAL_ID"))
   in_SERVICE_OPTION = Trim$(mPara("SERVICE_OPTION"))
   in_DISPOSAL_METHOD_ID = Trim$(mPara("DISPOSAL_METHOD_ID"))
   in_PROCESS_OPTION = Trim$(mPara("PROCESS_OPTION"))
     
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PROCESS_OPTION", in_PROCESS_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   
   If in_OFF_DISPOSAL_ID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFF_DISPOSAL_ID", in_OFF_DISPOSAL_ID) Then GoTo BEFORE_EXIT
   ElseIf in_DOC_NO <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding << BUG >> OFF_DISPOSAL_ID && DOC_NO are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   ServiceName = "E13_GetOffDisposal"
   If Not CallService(gSaSc, ServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   ' ทำไว้เพราะ Service ส่งข้อความ PUT_THAI_MSG เป็นข้อความเต็ม
   ' ทำให้ข้อความไม่สามารถมา CONCAT กับข้อความในฟังก์ชัน SASDShow_Return_Get ได้
   ' เลยเอาไว้แสดงข้อความ "ไม่พบข้อมูล" อย่างเดียว
   If SASDGetValue(gSaSc, lngSout, "RET_CODE") = RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   End If

   mDocDate = SASDGetValue(gSaSc, lngSout, "DOC_DATE")
   mDocNo = mPara("DOC_NO")
   
   mCommitteeMin1 = Trim$(SASDGetValue(gSaSc, lngSout, "COMMITTEE_MIN1"))
   mCommitteeMin2 = Trim$(SASDGetValue(gSaSc, lngSout, "COMMITTEE_MIN2"))
   mCommitteeMin3 = Trim$(SASDGetValue(gSaSc, lngSout, "COMMITTEE_MIN3"))
   mPositionMin1 = Trim$(SASDGetValue(gSaSc, lngSout, "POSITION_MIN1"))
   mPositionMin2 = Trim$(SASDGetValue(gSaSc, lngSout, "POSITION_MIN2"))
   mPositionMin3 = Trim$(SASDGetValue(gSaSc, lngSout, "POSITION_MIN3"))

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   ReDim pData(GCOL.C_COUNT - 1) As String
   
   Call SET_FormatPage
   
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 12
   mVSP.FontBold = G_FONTBOLDDETAIL

   If mPara("REPORT_CODE") = "EMSFD06" Then
      mVSP.TableBorder = tbNone
   Else
      mVSP.TableBorder = tbAll
   End If

   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(GCOL.C_OFF_DISPOSAL_D_ID, "OFF_DISPOSAL_D_ID")
      Call .SetValue(GCOL.C_JN5_ID, "JN5_ID")
      Call .SetValue(GCOL.C_JN5_ORG_ID, "JN5_ORG_ID")
      Call .SetValue(GCOL.C_JN5_ORG_CODE, "JN5_ORG_CODE")
      Call .SetValue(GCOL.C_JN5_ORG_SUBCODE, "JN5_ORG_SUBCODE")
      Call .SetValue(GCOL.C_JN5_ORG_NAME, "JN5_ORG_NAME")
      Call .SetValue(GCOL.C_JN5_BUDGET_TYPE, "JN5_BUDGET_TYPE")
      Call .SetValue(GCOL.C_JN5_DOC_NO, "JN5_DOC_NO")
      Call .SetValue(GCOL.C_JN5_DOC_DATE, "JN5_DOC_DATE")
      Call .SetValue(GCOL.C_JN5_BUDGET_YEAR, "JN5_BUDGET_YEAR")
      Call .SetValue(GCOL.C_JN5_FLAG_YEARLY, "JN5_FLAG_YEARLY")
      Call .SetValue(GCOL.C_JN5_D_ID, "JN5_D_ID")
      Call .SetValue(GCOL.C_OFF_P126_ID, "OFF_P126_ID")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
      Call .SetValue(GCOL.C_OFF_EQ_ID, "OFF_EQ_ID")
      Call .SetValue(GCOL.C_OFF_EQ_NO, "OFF_EQ_NO")
      Call .SetValue(GCOL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
      Call .SetValue(GCOL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
      Call .SetValue(GCOL.C_OFF_EQ_SERIAL_NO, "OFF_EQ_SERIAL_NO")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_CODE, "OFF_EQ_MAKE_CODE")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_NAME, "OFF_EQ_MAKE_NAME")
      Call .SetValue(GCOL.C_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_LAST_SALES_PRICE, "LAST_SALES_PRICE")
      Call .SetValue(GCOL.C_CURRENT_PRICE, "CURRENT_PRICE")
      Call .SetValue(GCOL.C_PRICE_MIN, "PRICE_MIN")
      Call .SetValue(GCOL.C_PRICE_SALES, "PRICE_SALES")
      Call .SetValue(GCOL.C_REMARK, "REMARK")
      Call .SetValue(GCOL.C_CANCEL_ANN_FLAG_D, "CANCEL_ANN_FLAG_D")
      Call .SetValue(GCOL.C_CANCEL_ANN_REASON_D, "CANCEL_ANN_REASON_D")
      Call .SetValue(GCOL.C_FIX_PRICE_FLAG, "FIX_PRICE_FLAG")
      Call .SetValue(GCOL.C_DENY_FLAG, "DENY_FLAG")

      For i = 1 To lngRowCount
         
         pData(GCOL.C_ORDER_NO) = i
         
         pData(GCOL.C_OFF_DISPOSAL_D_ID) = .GetValue(GCOL.C_OFF_DISPOSAL_D_ID)
         pData(GCOL.C_JN5_ID) = .GetValue(GCOL.C_JN5_ID)
         pData(GCOL.C_JN5_ORG_ID) = .GetValue(GCOL.C_JN5_ORG_ID)
         pData(GCOL.C_JN5_ORG_CODE) = .GetValue(GCOL.C_JN5_ORG_CODE)
         pData(GCOL.C_JN5_ORG_SUBCODE) = .GetValue(GCOL.C_JN5_ORG_SUBCODE)
         pData(GCOL.C_JN5_ORG_NAME) = .GetValue(GCOL.C_JN5_ORG_NAME)
         pData(GCOL.C_JN5_BUDGET_TYPE) = .GetValue(GCOL.C_JN5_BUDGET_TYPE)
         pData(GCOL.C_JN5_DOC_NO) = .GetValue(GCOL.C_JN5_DOC_NO)
         pData(GCOL.C_JN5_DOC_DATE) = .GetValue(GCOL.C_JN5_DOC_DATE)
         pData(GCOL.C_JN5_BUDGET_YEAR) = .GetValue(GCOL.C_JN5_BUDGET_YEAR)
         pData(GCOL.C_JN5_FLAG_YEARLY) = .GetValue(GCOL.C_JN5_FLAG_YEARLY)
         pData(GCOL.C_JN5_D_ID) = .GetValue(GCOL.C_JN5_D_ID)
         pData(GCOL.C_OFF_P126_ID) = .GetValue(GCOL.C_OFF_P126_ID)
         pData(GCOL.C_OFF_EQ_TYPE_ID) = .GetValue(GCOL.C_OFF_EQ_TYPE_ID)
         pData(GCOL.C_OFF_EQ_TYPE_CODE) = .GetValue(GCOL.C_OFF_EQ_TYPE_CODE)
         pData(GCOL.C_OFF_EQ_TYPE_NAME) = .GetValue(GCOL.C_OFF_EQ_TYPE_NAME)
         pData(GCOL.C_ASSET_OFF_EQ_ID) = .GetValue(GCOL.C_ASSET_OFF_EQ_ID)
         pData(GCOL.C_ASSET_OFF_EQ_CODE) = .GetValue(GCOL.C_ASSET_OFF_EQ_CODE)
         pData(GCOL.C_ASSET_OFF_EQ_NAME) = .GetValue(GCOL.C_ASSET_OFF_EQ_NAME)
         pData(GCOL.C_OFF_EQ_ID) = .GetValue(GCOL.C_OFF_EQ_ID)
         pData(GCOL.C_OFF_EQ_NO) = .GetValue(GCOL.C_OFF_EQ_NO)
         pData(GCOL.C_OFF_EQ_PROPERTY) = .GetValue(GCOL.C_OFF_EQ_PROPERTY)
         pData(GCOL.C_OFF_EQ_MODEL) = .GetValue(GCOL.C_OFF_EQ_MODEL)
         pData(GCOL.C_OFF_EQ_SERIAL_NO) = .GetValue(GCOL.C_OFF_EQ_SERIAL_NO)
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         pData(GCOL.C_OFF_EQ_MAKE_ID) = .GetValue(GCOL.C_OFF_EQ_MAKE_ID)
         pData(GCOL.C_OFF_EQ_MAKE_CODE) = .GetValue(GCOL.C_OFF_EQ_MAKE_CODE)
         pData(GCOL.C_OFF_EQ_MAKE_NAME) = .GetValue(GCOL.C_OFF_EQ_MAKE_NAME)
         pData(GCOL.C_UNIT_PRICE) = .GetValue(GCOL.C_UNIT_PRICE)
         
         pData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         pData(GCOL.C_LAST_SALES_PRICE) = Format_Number(.GetValue(GCOL.C_LAST_SALES_PRICE))
         pData(GCOL.C_CURRENT_PRICE) = Format_Number(.GetValue(GCOL.C_CURRENT_PRICE))
         '---
         pData(GCOL.C_PRICE_MIN) = .GetValue(GCOL.C_PRICE_MIN)
         pData(GCOL.C_PRICE_MIN_DISP) = Format_Number(pData(GCOL.C_PRICE_MIN))
         '---
         pData(GCOL.C_PRICE_SALES) = Format_Number(.GetValue(GCOL.C_PRICE_SALES))
         
         pData(GCOL.C_REMARK) = .GetValue(GCOL.C_REMARK)
         pData(GCOL.C_CANCEL_ANN_FLAG_D) = .GetValue(GCOL.C_CANCEL_ANN_FLAG_D)
         pData(GCOL.C_CANCEL_ANN_REASON_D) = .GetValue(GCOL.C_CANCEL_ANN_REASON_D)
         pData(GCOL.C_FIX_PRICE_FLAG) = .GetValue(GCOL.C_FIX_PRICE_FLAG)
         pData(GCOL.C_DENY_FLAG) = .GetValue(GCOL.C_DENY_FLAG)
         
         If pData(GCOL.C_CANCEL_ANN_FLAG_D) = FLAG_Y Then
            pData(GCOL.C_CANCEL_ANN_FLAG_DISP) = CONST_Y_DETAIL
         Else
            pData(GCOL.C_CANCEL_ANN_FLAG_DISP) = CONST_N_DETAIL
         End If
         
         'Format data
     
         pData(GCOL.C_QUANTITY) = Format_Number(pData(GCOL.C_QUANTITY), 0)
         pData(GCOL.C_UNIT_PRICE) = Format_Number(pData(GCOL.C_UNIT_PRICE), 2)
         pData(GCOL.C_PRICE_MIN) = Format_Number(pData(GCOL.C_PRICE_MIN), 2)
      
         If mPara("REPORT_CODE") = "EMSFD06" Then
            strprint = i & "|" & pData(GCOL.C_OFF_EQ_MAKE_NAME) & "|" & pData(GCOL.C_ASSET_OFF_EQ_NAME) & "|" & pData(GCOL.C_OFF_EQ_NO) & "|" & pData(GCOL.C_QUANTITY) & "|" & pData(GCOL.C_UNIT_PRICE) & "|" & pData(GCOL.C_PRICE_MIN) & "|" & pData(GCOL.C_REMARK)
            Call PrintDetail(strprint, CONST_FORMAT_TABLE_DETAIL)
         Else
            strprint = i & "|" & pData(GCOL.C_OFF_EQ_MAKE_NAME) & "|" & pData(GCOL.C_ASSET_OFF_EQ_NAME) & "|" & pData(GCOL.C_OFF_EQ_NO) & "|" & pData(GCOL.C_QUANTITY) & "|" & pData(GCOL.C_REMARK)
            Call PrintDetail(strprint, CONST_FORMAT_TABLE_DETAIL2)
         End If
         
      Next i
   
   End With
   
   If mPara("REPORT_CODE") = "EMSFD06" Then
      
      PrintCommittee
      
   End If
   
   mVSP.EndDoc
   Call PrintOverlayPageNo(mVSP, , mOverleyY)
   mblPrintCommittee = False
   
   preview_report = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   Err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Function DateYMD2LongThaiDate(pDateYYYYMMDD As String) As String
   On Error GoTo ErrHandle
   Dim strTEMP() As String
   Dim strDate As String

   strTEMP() = Split(ThaiLongDate(mDocDate), Space$(1))
   If UBound(strTEMP()) > 0 Then
      strDate = "วันที่ " & strTEMP(0) & " เดือน " & strTEMP(1) & " พ.ศ. " & strTEMP(2)
   End If
   
   DateYMD2LongThaiDate = strDate
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DateYMD2LongThaiDate")
   Err.Raise gErrhandler.LastErrNo, "DateYMD2LongThaiDate", gErrhandler.LastErrMsg
End Function

Private Sub PrintHeaderReport()
   On Error GoTo ErrHandle
   Dim blnFBold As Boolean
   Dim lngFSize As Long
   Dim tblBorder As TableBorderSettings
   Dim sCaption1 As String, sCaption2 As String
   Dim sCaption3 As String, sCaption4 As String
   Dim sCaption5 As String
   Dim sHeader As String

   If mPara("REPORT_CODE") = "EMSFD06" Then
      sCaption1 = "|บัญชีประเมินราคาขั้นต่ำ|"
      sCaption2 = "|ตามประกาศขายทอดตลาดที่" & Space$(2) & mDocNo & "|"
      sCaption3 = "|" & DateYMD2LongThaiDate(mDocDate) & "|วันที่พิมพ์ :" & Space$(2) & Left$(mPara("DATETIME"), 16) & ""
   Else
      sCaption1 = "|บัญชีแนบท้ายประกาศขายทอดตลาดที่" & Space$(2) & mDocNo & "|"
      sCaption2 = "|" & DateYMD2LongThaiDate(mDocDate) & "|วันที่พิมพ์ :" & Space$(2) & Left$(mPara("DATETIME"), 16) & ""
   End If

   With mVSP
      
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP  ' 16
      .FontBold = G_FONTBOLDTOP
      .TableBorder = tbNone
     
      If mPara("REPORT_CODE") = "EMSFD06" Then
         .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption1, mCol, , , , , False, True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
         .EndTable
       
         .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption2, mCol, , , , , False, True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 1)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 1)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
         .EndTable
      
         .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption3, mCol, , , , , , True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 1)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 1)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
         .EndTable
      Else
         .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT2, "", sCaption1, mCol, , , , , False, True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
         .EndTable
          
         .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT2, "", sCaption2, mCol, , , , , False, True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 1)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 1)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
         .EndTable
      End If
         
      .FontSize = lngFSize
      .FontBold = blnFBold
      .TableBorder = tblBorder

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTable()
   On Error GoTo ErrHandle

   Dim blnFBold As Boolean
   Dim lngFSize As Long
   Dim tblBorder As TableBorderSettings
   Dim sCaption As String
   Dim sCaption2 As String
   Dim sHeader As String
   Dim lngstartY As Long
   Dim lngLineSpacing As Long

   With mVSP

      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      lngstartY = .currentY
      lngLineSpacing = .LineSpacing
   
      .FontName = G_FONTNAMEHEADER
      .FontSize = 12 'G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
       
      .TableBorder = tbAll

      If mPara("REPORT_CODE") = "EMSFD06" Then
         .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'top
      
         sCaption = "ลำดับ|รายการ||หมายเลขครุภันฑ์|จำนวน|ราคาซื้อ|ราคาประเมิน|หมายเหตุ"
         sCaption2 = "ที่|ชื่อยี่ห้อ|ชื่อครุภัณฑ์|||หรือได้มา|ขั้นต่ำ||"
         Call .StartTable
      
         Call .AddTable(CONST_FORMAT_TABLE_HEAD, " ", sCaption, mCol, , , , , , True)
         Call .AddTable(CONST_FORMAT_TABLE_HEAD, " ", sCaption2, mCol, , , , , , True)
      
         Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
         Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 8)
         Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
         Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)
         Call .TableCell(2, tcRowSpan, 1, 6, 2, 6)
         Call .TableCell(2, tcRowSpan, 1, 7, 2, 7)
         Call .TableCell(2, tcRowSpan, 1, 8, 2, 8)
         Call .TableCell(2, tcColSpan, 1, 2, 1, 3)
      
         Call .EndTable
      
      Else
         .FreeLine
         lngstartY = .currentY
         .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'top
      
         sCaption = "ลำดับที่|รายการ||หมายเลขครุภัณฑ์|จำนวน|หมายเหตุ"
         sCaption2 = "|ชื่อยี่ห้อ|ชื่อครุภัณฑ์|||"
      
         Call .StartTable
      
         Call .AddTable(CONST_FORMAT_TABLE_HEAD2, " ", sCaption, mCol, , , , , , True)
         Call .AddTable(CONST_FORMAT_TABLE_HEAD2, " ", sCaption2, mCol, , , , , , True)
      
         Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
         Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 6)
         Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
         Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)
         Call .TableCell(2, tcRowSpan, 1, 6, 2, 6)
         Call .TableCell(2, tcColSpan, 1, 2, 1, 3)
      
         Call .EndTable
      End If

      .DrawLine mVSP.MarginLeft, lngstartY, mVSP.MarginLeft, mVSP.currentY 'left
      .DrawLine mVSP.PageWidth - mVSP.MarginRight, lngstartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'right
      .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'bottom
   
      .LineSpacing = lngLineSpacing
      .FontSize = lngFSize
      .FontBold = blnFBold
      .TableBorder = tblBorder

      mLastYofHeader = .currentY
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

Private Sub SET_FormatPage()
   On Error GoTo ErrHandle

   With mVSP
      .PaperSize = pprA4
      .Orientation = orPortrait
   
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 500 'G_MARGINLEFT
      .MarginRight = 500 'G_MARGINRIGHT

      .TableBorder = tbNone
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_FORMATPAGE")
   Err.Raise gErrhandler.LastErrNo, "SET_FORMATPAGE", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail(ByVal pStrPrint As String, ByVal pStrFormat As String)
   On Error GoTo ErrHandle
   Dim blnFBold As Boolean
   Dim lngFSize As Long
   Dim tblBorder As TableBorderSettings

   With mVSP
   
      '*******************เก็บค่า*************************
      blnFBold = .FontBold
      lngFSize = .FontSize
      tblBorder = .TableBorder
      '***************************************************
   
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
   
      If mPara("REPORT_CODE") = "EMSFD06" Then
         Call .AddTable_MAdj(pStrFormat, pStrPrint, mCol, "0|0|0|0|0.86|0|0|0")
      Else
         Call .AddTable_MAdj(pStrFormat, pStrPrint, mCol, "0|0|0|0|0.86|0")
      End If
      
      '*******************คืนค่า**************************
      .FontBold = blnFBold
      .FontSize = lngFSize
      .TableBorder = tblBorder
      '***************************************************
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintCommittee()
   On Error GoTo ErrHandle
   Dim blnFBold As Boolean
   Dim lngFSize As Long
   Dim tblBorder As TableBorderSettings

   Dim strPrint1 As String
   Dim strPrint2 As String
   Dim strPrint3 As String
   Dim strPrint4 As String
   Dim strPrint5 As String
   Dim strPrint6 As String
   Dim strPrint7 As String
   Dim strPrint8 As String
   Dim strPrint9 As String

   Dim strFormat1 As String
   Dim strFormat2 As String
   Dim strFormat3 As String
   Dim strFormat4 As String

   With mVSP
   
      If .currentY + CONST_FIX_Y_COMMITTEE > .PageHeight - .MarginBottom Then
         .NewPage
      End If
   
      mblPrintCommittee = True
   
      .currentY = .PageHeight - .MarginBottom - CONST_FIX_Y_COMMITTEE
   
      '*******************เก็บค่า*************************
      blnFBold = .FontBold
      lngFSize = .FontSize
      tblBorder = .TableBorder
      '***************************************************
   
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 14 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
   
      strFormat1 = ">38|<30|<32" & VSP_NEW_LINE
      strPrint1 = "|คณะกรรมการประเมินราคาขั้นต่ำ|"
   
      strFormat2 = ">38|^30|<32" & VSP_NEW_LINE
      strPrint2 = "ลงชื่อ|" & String$(48, ".") & "|ประธานกรรมการประเมินราคาขั้นต่ำ"
      strPrint3 = "ลงชื่อ|" & String$(48, ".") & "|กรรมการ"
   
      strFormat3 = ">36|<1|^30|<1|<32" & VSP_NEW_LINE
      strPrint4 = "|(|" & mCommitteeMin1 & "|)|"
      strPrint5 = "|(|" & mCommitteeMin2 & "|)|"
      strPrint6 = "|(|" & mCommitteeMin3 & "|)|"
   
      strFormat4 = ">38|^30|32" & VSP_NEW_LINE
      strPrint7 = "ตำแหน่ง|" & mPositionMin1 & "|"
      strPrint8 = "ตำแหน่ง|" & mPositionMin2 & "|"
      strPrint9 = "ตำแหน่ง|" & mPositionMin3 & "|"

      Call .AddTable(strFormat1, " ", strPrint1, mCol, , , , , , True)
   
      Call .AddTable(strFormat2, " ", strPrint2, mCol, , , , , , True)
      Call .AddTable(strFormat3, " ", strPrint4, mCol, , , , , , True)
      Call .AddTable(strFormat4, " ", strPrint7, mCol, , , , , , True)
   
      '   .FreeLine
   
      Call .AddTable(strFormat2, " ", strPrint3, mCol, , , , , , True)
      Call .AddTable(strFormat3, " ", strPrint5, mCol, , , , , , True)
      Call .AddTable(strFormat4, " ", strPrint8, mCol, , , , , , True)

      '   .FreeLine

      Call .AddTable(strFormat2, " ", strPrint3, mCol, , , , , , True)
      Call .AddTable(strFormat3, " ", strPrint6, mCol, , , , , , True)
      Call .AddTable(strFormat4, " ", strPrint9, mCol, , , , , , True)
      
      '*******************คืนค่า**************************
      .FontBold = blnFBold
      .FontSize = lngFSize
      .TableBorder = tblBorder
      '***************************************************
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCommittee")
   Err.Raise gErrhandler.LastErrNo, "PrintCommittee", gErrhandler.LastErrMsg
End Sub
