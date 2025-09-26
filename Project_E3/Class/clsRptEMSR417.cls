VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR417"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSR416"
Private Const REPORT_NAME As String = "รายงานสรุปจำนวนการซ่อมแยกระบบ"
Private Const SCREEN_ID As String = "EMSR417"

Private mBudgetEquipTypeDesc As String

Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private Const CONST_ADJ_Y = 100
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
'''''''''''''''NEW
Private Const CONST_FORMAT_HEADER_REPORT = "<12|^76|>12" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<33|^34|>33" & VSP_NEW_LINE
Private Const CONST_FORMAT_TITLE_DOH_NO = " <8|^15|^77" & VSP_NEW_LINE
Private Const CONST_FORMAT_TITLE_TYPE_CODE = " <5|^15|>5|^10|>5|>15|^35" & VSP_NEW_LINE
Private Const CONST_FORMAT_TITLE_OWNER = " <5|<35|^60" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE = " ^13|^13|^7|^7|^7|^7|^7|^7|^7|^7|^7|^7|^7|^7" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = " <13|<13|>7|>7|>7|>7|>7|>7|>7|>7|>7|>7|>7|>7" & VSP_NEW_LINE
Private Const CONST_FORMAT_TOTAL_TABLE = " >26|>7|>7|>7|>7|>7|>7|>7|>7|>7|>7|>7|>7" & VSP_NEW_LINE
Private lngStartCurrentX As Double
Private lngStartCurrentY As Double

Private Const CONST_COL_COUNT = 17
Private Const CONST_EQ_MAKE_CODE = 0
Private Const CONST_EQ_MAKE_NAME = 1
Private Const CONST_EQ_MODEL_CODE = 2
Private Const CONST_EQ_MODEL_NAME = 3
Private Const CONST_COL0 = 4
Private Const CONST_Col1 = 5
Private Const CONST_Col2 = 6
Private Const CONST_COL3 = 7
Private Const CONST_COL4 = 8
Private Const CONST_COL5 = 9
Private Const CONST_COL6 = 10
Private Const CONST_COL7 = 11
Private Const CONST_COL8 = 12
Private Const CONST_COL9 = 13
Private Const CONST_COL10 = 14
Private Const CONST_COL11 = 15
Private Const CONST_COL12 = 16

Private mblLastPage As Boolean
Private Sub Class_Initialize()
On Error GoTo ErrHandle
   Set mPara = New Collection
   mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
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
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle
   Call mPara.Add(Item, Key)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
   err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CGrdArray)
On Error GoTo ErrHandle
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_CGridArray")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_CGridArray", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
On Error GoTo ErrHandle
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_clsReport_CGridArrayIndex")
   err.Raise gErrhandler.LastErrNo, "PropLet_clsReport_CGridArrayIndex", gErrhandler.LastErrMsg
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
   err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then GoTo BEFORE_EXIT
   clsReport_Previews = Preview_Report(errcode)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   If mblLastPage = True Then
      mVSP.CancelPrintFile = False
   Else
      mVSP.CancelPrintFile = True
   End If
   Call PrintFooter
   mVSP.CancelPrintFile = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   Else
      lngStartCurrentX = mVSP.currentX
      lngStartCurrentY = mVSP.currentY
   End If
   mVSP.currentX = lngStartCurrentX
   mVSP.currentY = lngStartCurrentY
   If Not mCancelPrintHeaderReport Then
      Call PrintHeaderReport
      
   End If
   If Not mCancelPrintHeaderTable Then
      Call PrintHeaderTable
'      Call PrintFooter
   End If
   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Function Preview_Report(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long
Dim sData As String
Dim pData() As String
Dim dData() As Long
Dim i As Long
Dim data_pipe As String

Dim in_ORG_ID As String
Dim in_EQUIP_BUDGET_TYPE As String
Dim in_EQ_TYPE_CODE As String
Dim in_EQ_MAKE_CODE As String
Dim in_EQ_MODEL_CODE As String
Dim in_OWNER_ORG_ID As String
Dim in_DOH_NO As String
Dim in_F104_DATE_FROM As String
Dim in_F104_DATE_TO As String

Dim out_EQ_MAKE_CODE As String
Dim out_EQ_MAKE_NAME As String
Dim out_EQ_MODEL_CODE As String
Dim out_EQ_MODEL_NAME As String
Dim out_COL0 As String
Dim out_Col1 As String
Dim out_Col2 As String
Dim out_COL3 As String
Dim out_COL4 As String
Dim out_COL5 As String
Dim out_COL6 As String
Dim out_COL7 As String
Dim out_COL8 As String
Dim out_COL9 As String
Dim out_COL10 As String
Dim out_COL11 As String
Dim out_COL12 As String

Dim lng_EQ_MAKE_CODE As Long
Dim lng_EQ_MAKE_NAME As Long
Dim lng_EQ_MODEL_CODE As Long
Dim lng_EQ_MODEL_NAME As Long
Dim lng_COL0 As Long
Dim lng_Col1 As Long
Dim lng_Col2 As Long
Dim lng_COL3 As Long
Dim lng_COL4 As Long
Dim lng_COL5 As Long
Dim lng_COL6 As Long
Dim lng_COL7 As Long
Dim lng_COL8 As Long
Dim lng_COL9 As Long
Dim lng_COL10 As Long
Dim lng_COL11 As Long
Dim lng_COL12 As Long

Dim ServiceName As String
Dim blnEOF As Boolean
Dim dblTotal As Double
Dim sPreviousDate As String
Dim row As Long
   Preview_Report = False
   
   in_ORG_ID = Trim$(mPara("ORG_ID"))
   in_EQUIP_BUDGET_TYPE = Trim$(mPara("BUDGET_EQUIP_TYPE"))
   in_EQ_TYPE_CODE = Trim$(mPara("EQ_TYPE_CODE"))
   in_EQ_MAKE_CODE = Trim$(mPara("EQ_MAKE_CODE"))
   in_EQ_MODEL_CODE = Trim$(mPara("EQ_MODEL_CODE"))
   in_OWNER_ORG_ID = Trim$(mPara("OWNER_ORG_ID"))
   in_DOH_NO = Trim$(mPara("DOH_NO"))
   in_DOH_NO = Replace(Replace(in_DOH_NO, "-", ""), "_", "")
   in_F104_DATE_FROM = Trim$(mPara("F104_DATE_FROM"))
   in_F104_DATE_TO = Trim$(mPara("F104_DATE_TO"))

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", in_EQUIP_BUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", in_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   
   If in_EQ_MAKE_CODE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", in_EQ_MAKE_CODE) Then GoTo BEFORE_EXIT
   End If
   If in_EQ_MODEL_CODE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_CODE", in_EQ_MODEL_CODE) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "OWNER_ORG_ID", in_OWNER_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_NO", in_DOH_NO) Then GoTo BEFORE_EXIT
   
   If IsDate(in_F104_DATE_FROM) Then
      If Not SASDAddVar(gSASc, pSASD, "F104_DATE_FROM", DateDMY2YMD(in_F104_DATE_FROM)) Then GoTo BEFORE_EXIT
   End If
   If IsDate(in_F104_DATE_TO) Then
      If Not SASDAddVar(gSASc, pSASD, "F104_DATE_TO", DateDMY2YMD(in_F104_DATE_TO)) Then GoTo BEFORE_EXIT
   End If
   
   ServiceName = "E4_RepEMSR416"
   If Not CallService(gSASc, ServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   ElseIf val(sData) > RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   out_EQ_MAKE_CODE = SASDGetValue(gSASc, rcode, "EQ_MAKE_CODE")
   out_EQ_MAKE_NAME = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
   out_EQ_MODEL_CODE = SASDGetValue(gSASc, rcode, "EQ_MODEL_CODE")
   out_EQ_MODEL_NAME = SASDGetValue(gSASc, rcode, "EQ_MODEL_NAME")
   out_COL0 = SASDGetValue(gSASc, rcode, "COL0")
   out_Col1 = SASDGetValue(gSASc, rcode, "Col1")
   out_Col2 = SASDGetValue(gSASc, rcode, "Col2")
   out_COL3 = SASDGetValue(gSASc, rcode, "COL3")
   out_COL4 = SASDGetValue(gSASc, rcode, "COL4")
   out_COL5 = SASDGetValue(gSASc, rcode, "COL5")
   out_COL6 = SASDGetValue(gSASc, rcode, "COL6")
   out_COL7 = SASDGetValue(gSASc, rcode, "COL7")
   out_COL8 = SASDGetValue(gSASc, rcode, "COL8")
   out_COL9 = SASDGetValue(gSASc, rcode, "COL9")
   out_COL10 = SASDGetValue(gSASc, rcode, "COL10")
   out_COL11 = SASDGetValue(gSASc, rcode, "COL11")
   out_COL12 = SASDGetValue(gSASc, rcode, "COL12")

   lngRowCount = val(SASDGetValue(gSASc, rcode, ROW_COUNT))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim dData(CONST_COL_COUNT - 1) As Long
   
   lng_EQ_MAKE_CODE = 1
   lng_EQ_MAKE_NAME = 1
   lng_EQ_MODEL_CODE = 1
   lng_EQ_MODEL_NAME = 1
   lng_COL0 = 1
   lng_Col1 = 1
   lng_Col2 = 1
   lng_COL3 = 1
   lng_COL4 = 1
   lng_COL5 = 1
   lng_COL6 = 1
   lng_COL7 = 1
   lng_COL8 = 1
   lng_COL9 = 1
   lng_COL10 = 1
   lng_COL11 = 1
   lng_COL12 = 1

   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 12
   mVSP.FontBold = G_FONTBOLDDETAIL

   mVSP.TableBorder = tbAll
   
   row = 1

      dData(CONST_COL0) = 0
      dData(CONST_Col1) = 0
      dData(CONST_Col2) = 0
      dData(CONST_COL3) = 0
      dData(CONST_COL4) = 0
      dData(CONST_COL5) = 0
      dData(CONST_COL6) = 0
      dData(CONST_COL7) = 0
      dData(CONST_COL8) = 0
      dData(CONST_COL9) = 0
      dData(CONST_COL10) = 0
      dData(CONST_COL11) = 0
      dData(CONST_COL12) = 0
      
   For i = 1 To lngRowCount
      data_pipe = ""

      pData(CONST_EQ_MAKE_CODE) = Trim$(GetParam(out_EQ_MAKE_CODE, lng_EQ_MAKE_CODE, blnEOF))
      pData(CONST_EQ_MAKE_NAME) = Trim$(GetParam(out_EQ_MAKE_NAME, lng_EQ_MAKE_NAME, blnEOF))
      pData(CONST_EQ_MODEL_CODE) = Trim$(GetParam(out_EQ_MODEL_CODE, lng_EQ_MODEL_CODE, blnEOF))
      pData(CONST_EQ_MODEL_NAME) = Trim$(GetParam(out_EQ_MODEL_NAME, lng_EQ_MODEL_NAME, blnEOF))
      pData(CONST_COL0) = Trim$(GetParam(out_COL0, lng_COL0, blnEOF))
      pData(CONST_Col1) = Trim$(GetParam(out_Col1, lng_Col1, blnEOF))
      pData(CONST_Col2) = Trim$(GetParam(out_Col2, lng_Col2, blnEOF))
      pData(CONST_COL3) = Trim$(GetParam(out_COL3, lng_COL3, blnEOF))
      pData(CONST_COL4) = Trim$(GetParam(out_COL4, lng_COL4, blnEOF))
      pData(CONST_COL5) = Trim$(GetParam(out_COL5, lng_COL5, blnEOF))
      pData(CONST_COL6) = Trim$(GetParam(out_COL6, lng_COL6, blnEOF))
      pData(CONST_COL7) = Trim$(GetParam(out_COL7, lng_COL7, blnEOF))
      pData(CONST_COL8) = Trim$(GetParam(out_COL8, lng_COL8, blnEOF))
      pData(CONST_COL9) = Trim$(GetParam(out_COL9, lng_COL9, blnEOF))
      pData(CONST_COL10) = Trim$(GetParam(out_COL10, lng_COL10, blnEOF))
      pData(CONST_COL11) = Trim$(GetParam(out_COL11, lng_COL11, blnEOF))
      pData(CONST_COL12) = Trim$(GetParam(out_COL12, lng_COL12, blnEOF))


         data_pipe = pData(CONST_EQ_MAKE_NAME) & "|"
         data_pipe = data_pipe & pData(CONST_EQ_MODEL_NAME) & "|"
         data_pipe = data_pipe & Format_Number(pData(CONST_Col1), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(pData(CONST_Col2), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(pData(CONST_COL3), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(pData(CONST_COL4), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(pData(CONST_COL5), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(pData(CONST_COL6), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(pData(CONST_COL7), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(pData(CONST_COL8), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(pData(CONST_COL9), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(pData(CONST_COL10), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(pData(CONST_COL11), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(pData(CONST_COL12), 0, True) & VSP_NEW_LINE
         
     
      Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, data_pipe, mVSP.PageHeight - (mVSP.MarginBottom + 300))
      
      mVSP.TableBorder = tbAll
      Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, " ", data_pipe, mCol, , , , , , True)
   
      dData(CONST_COL0) = dData(CONST_COL0) + val(pData(CONST_COL0))
      dData(CONST_Col1) = dData(CONST_Col1) + val(pData(CONST_Col1))
      dData(CONST_Col2) = dData(CONST_Col2) + val(pData(CONST_Col2))
      dData(CONST_COL3) = dData(CONST_COL3) + val(pData(CONST_COL3))
      dData(CONST_COL4) = dData(CONST_COL4) + val(pData(CONST_COL4))
      dData(CONST_COL5) = dData(CONST_COL5) + val(pData(CONST_COL5))
      dData(CONST_COL6) = dData(CONST_COL6) + val(pData(CONST_COL6))
      dData(CONST_COL7) = dData(CONST_COL7) + val(pData(CONST_COL7))
      dData(CONST_COL8) = dData(CONST_COL8) + val(pData(CONST_COL8))
      dData(CONST_COL9) = dData(CONST_COL9) + val(pData(CONST_COL9))
      dData(CONST_COL10) = dData(CONST_COL10) + val(pData(CONST_COL10))
      dData(CONST_COL11) = dData(CONST_COL11) + val(pData(CONST_COL11))
      dData(CONST_COL12) = dData(CONST_COL12) + val(pData(CONST_COL12))
 
   Next
   
         data_pipe = "รวม  |"
         data_pipe = data_pipe & Format_Number(dData(CONST_Col1), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(dData(CONST_Col2), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(dData(CONST_COL3), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(dData(CONST_COL4), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(dData(CONST_COL5), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(dData(CONST_COL6), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(dData(CONST_COL7), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(dData(CONST_COL8), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(dData(CONST_COL9), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(dData(CONST_COL10), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(dData(CONST_COL11), 0, True) & "|"
         data_pipe = data_pipe & Format_Number(dData(CONST_COL12), 0, True) & VSP_NEW_LINE
         
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TOTAL_TABLE, data_pipe, mVSP.PageHeight - (mVSP.MarginBottom + 300))
   Call mVSP.AddTable(CONST_FORMAT_TOTAL_TABLE, " ", data_pipe, mCol, , , , , , True)
   
   mblLastPage = True
   
   mVSP.EndDoc
   Preview_Report = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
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
Dim y1 As Long


   sCaption1 = "|" & REPORT_NAME & "|หน้าที่" & space$(2) & mVSP.CurrentPage & VSP_NEW_LINE

   sCaption2 = "||วันที่พิมพ์ :" & space$(2) & Left$(mPara("DATETIME"), 16) & VSP_NEW_LINE


With mVSP
      
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP  ' 16
      .FontBold = G_FONTBOLDTOP
      .TableBorder = tbNone
     
     
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption1, mCol, , , , , , True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable
       
      .StartTable
'         Call .AddTable(CONST_FORMAT_HEADER_REPORT2, "", sCaption2, mCol, , , , , , True)
'         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
'         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
'         Call .TableCell(12, tcFontSize, 1, 1)
'         Call .TableCell(12, tcFontSize, 1, 3)
'         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 1)
'         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable

      .FontSize = lngFSize
      .FontBold = blnFBold
      .TableBorder = tblBorder

End With

   If Trim(mPara("DOH_NO")) <> gConstMachineFormat9 And Trim(mPara("DOH_NO")) <> gConstMachineFormat8 Then
      sCaption1 = mPara("DOH_NO")
   Else
      sCaption1 = ""
   End If
   mVSP.TableBorder = tbNone
   sCaption2 = "หมายเลข|" & sCaption1 & "|วันที่พิมพ์ :" & space$(2) & Left$(mPara("DATETIME"), 16) & VSP_NEW_LINE
   Call mVSP.AddTable(" <8|^15|>77" & VSP_NEW_LINE, "", sCaption2, mCol, , , , , , True)
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 85
   Call DrawLineHorizonSpecial(mVSP, mCol(), " <8|^15|^77" & VSP_NEW_LINE, 2, 2)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   sCaption2 = "รหัส|" & mPara("EQ_TYPE_CODE") & "|ยี่ห้อ|" & mPara("EQ_MAKE_NAME") & "|รุ่น|" & mPara("EQ_MODEL_NAME") & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(" <4|^15|>4|^20|>3|^20|^22" & VSP_NEW_LINE, "", sCaption2, mCol, , , , , , True)
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 85
   Call DrawLineHorizonSpecial(mVSP, mCol(), " <4|^15|>4|^20|>3|^20|^22" & VSP_NEW_LINE, 2, 2)
   Call DrawLineHorizonSpecial(mVSP, mCol(), " <4|^15|>4|^20|>3|^20|^22" & VSP_NEW_LINE, 4, 4)
   Call DrawLineHorizonSpecial(mVSP, mCol(), " <4|^15|>4|^20|>3|^20|^22" & VSP_NEW_LINE, 6, 6)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   If Trim(mPara("OWNER_ORG_ID")) <> "" Then
      sCaption1 = mPara("OWNER_ORG_FULL")
   Else
      sCaption1 = ""
   End If
   
   sCaption2 = "สังกัด|" & sCaption1 & "|" & VSP_NEW_LINE
   Call mVSP.AddTable(" <5|<40|^55" & VSP_NEW_LINE, "", sCaption2, mCol, , , , , , True)
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 85
   Call DrawLineHorizonSpecial(mVSP, mCol(), " <5|<40|^55" & VSP_NEW_LINE, 2, 2)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   sCaption2 = "วันที่ใบเบิก จาก|" & mPara("F104_DATE_FROM") & "|ถึง|" & mPara("F104_DATE_TO") & "|" & VSP_NEW_LINE
   Call mVSP.AddTable("<11|^15|>3|^15|^49" & VSP_NEW_LINE, "", sCaption2, mCol, , , , , , True)
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 85
   Call DrawLineHorizonSpecial(mVSP, mCol(), "<11|^15|>3|^15|^49" & VSP_NEW_LINE, 2, 2)
   Call DrawLineHorizonSpecial(mVSP, mCol(), "<11|^15|>3|^15|^49" & VSP_NEW_LINE, 4, 4)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   mVSP.FontSize = lngFSize
   mVSP.FontBold = blnFBold
   mVSP.TableBorder = tblBorder
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub

Private Function PrintTextCondition(blPrintTextCondition As Boolean) As String
On Error GoTo ErrHandle

   
   If blPrintTextCondition = False Then
      PrintTextCondition = "เงื่อนไข : "
      blPrintTextCondition = True
   Else
      PrintTextCondition = ""
   End If
   

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTextCondition")
   err.Raise gErrhandler.LastErrNo, "PrintTextCondition", gErrhandler.LastErrMsg
End Function

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption As String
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
   .TableBorder = tbColumns
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   sCaption = "ยี่ห้อ|รุ่น|000|010|020|030|040|050|060|070|080|090|110|130" & VSP_NEW_LINE
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, " ", sCaption, mCol, , , , , , True)
   
   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.MarginLeft, mVSP.currentY
   .DrawLine mVSP.PageWidth - mVSP.MarginRight, lngstartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   
   .LineSpacing = lngLineSpacing
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder
End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

Private Sub SET_FormatPage()
On Error GoTo ErrHandle

   With mVSP
      .PaperSize = pprA4
      .Orientation = orPortrait
   
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT

      .TableBorder = tbNone
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_FORMATPAGE")
   err.Raise gErrhandler.LastErrNo, "SET_FORMATPAGE", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

   With mVSP
   
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   
      .FontName = G_FONTNAMEBOTTOM
      .FontSize = G_FONTSIZEBOTTOM
      .FontBold = G_FONTBOLDBOTTOM
      
      yy = mVSP.currentY
      XX = mVSP.currentX
      .currentX = mVSP.MarginLeft
      .currentY = mVSP.PageHeight - (mVSP.MarginBottom + 300)
      .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      .TextAlign = taLeftMiddle
      .Text = "รหัสรายงาน : " & SCREEN_ID
      .TextAlign = taCenterMiddle
      .Text = "กรมทางหลวง"
      .TextAlign = taRightMiddle
      .Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
      .currentX = XX
      .currentY = yy
      
'*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintFooter")
   err.Raise gErrhandler.LastErrNo, "PrintFooter", gErrhandler.LastErrMsg
End Sub




