VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR819"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR819"
Private Const SCREEN_ID As String = "EMSR819"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private mOverleyY As Double
Private Const CONST_FORMAT_HEADER_REPORT = "<100|" & VSP_NEW_LINE
'Private Const CONST_FORMAT_TABLE_ORG = "^5|^12|^8|^25|^18|^13|^7|^10|^12|^15;"           'พี่ lerk บอกให้ซ่อน 1 field
'Private Const CONST_FORMAT_DETAIL_TABLE_ORG = "^5|<12|^8|<25|^18|^13|^7|^10|^12|^15;"    'พี่ lerk บอกให้ซ่อน 1 field
Private Const CONST_FORMAT_TABLE_ORG = "       ^6|^11|^37|^7|^10|^12|^18" & VSP_NEW_LINE '7 cols
Private Const CONST_FORMAT_DETAIL_TABLE_ORG = "^6|^11|<37|^7|^10|<12|<18" & VSP_NEW_LINE '7 cols
Private Const CONST_FORMAT_TABLE_ORG2 = "       ^6|^11|^43|^7|^10|^24" & VSP_NEW_LINE '6 cols
Private Const CONST_FORMAT_DETAIL_TABLE_ORG2 = "^6|^11|<43|^7|^10|<24" & VSP_NEW_LINE '6 cols

Private Const CONST_FORMAT_TABLE_EQ = "       ^6|^11|^7|^32|^7|^10|^12|^16" & VSP_NEW_LINE '8 cols
Private Const CONST_FORMAT_DETAIL_TABLE_EQ = "^6|^11|<7|<32|^7|^10|<12|<16" & VSP_NEW_LINE '8 cols
Private Const CONST_FORMAT_TABLE_EQ2 = "       ^6|^11|^7|^38|^7|^10|^2" & VSP_NEW_LINE '7 cols
Private Const CONST_FORMAT_DETAIL_TABLE_EQ2 = "^6|^11|<7|<38|^7|^10|<22" & VSP_NEW_LINE '7 cols

Private Type TypeMachine
   No As String                     'ลำดับที่
   ORG_CODE_SCODE As String         'รหัสหน่วยงาน
   Org_Name As String               'ชื่อหน่วยงาน
   DOH_NO As String                 'หมายเลขเครื่องจักรกล
   EQ_TYPE_CODE As String           'รหัสประเภท
   EQ_TYPE_NAME  As String          'ชื่อประเภท
   EQ_MAKE_MODEL_NAME As String     'รุ่น / ยี่ห้อ
   CHASSIS_NUM As String            'หมายเลขคัชซีส์(ตัวรถ)
   ENGINE_NUM As String             'หมายเลขเครื่องยนต์
   TIME_YEAR As String               'ครั้งที่
   APPROVE_DATE As String           'วันที่อนุมัติ
   FLAG_CONFIRM_DISPOSAL As String          'Y : จำหน่าย N : ยังจำหน่าย
   DISPOSAL_METHOD_NAME As String   'เหตุผลการจำหน่าย/วิธีจำหน่าย

End Type

Private mReport() As TypeMachine
Private Const CONST_COL_COUNT = 15
Private Const CONST_ORG_CODE_SCODE = 0         'รหัสหน่วยงาน
Private Const CONST_ORG_NAME = 1               'ชื่อหน่วยงาน
Private Const CONST_DOH_NO = 2                 'หมายเลขเครื่องจักรกล
Private Const CONST_EQ_TYPE_NAME = 3           'ชื่อประเภท
Private Const CONST_EQ_MAKE_MODEL_NAME = 4     'รุ่น / ยี่ห้อ
Private Const CONST_CHASSIS_NUM = 5            'หมายเลขคัชซีส์(ตัวรถ)
Private Const CONST_ENGINE_NUM = 6             'หมายเลขเครื่องยนต์
Private Const CONST_TIMES_NO = 7               'ครั้งที่
Private Const CONST_BUDGET_YEAR = 8            'ปีงบประมาณ
Private Const CONST_APPROVE_DATE = 9           'วันที่อนุมัติ
Private Const CONST_FLAG_CONFIRM_DISPOSAL = 10         'Y : จำหน่าย N : ยังจำหน่าย
Private Const CONST_DISPOSAL_METHOD_NAME = 11  'เหตุผลการจำหน่าย/วิธีจำหน่าย
Private Const CONST_EQ_TYPE_CODE = 12          'รหัสประเภท
Private Const CONST_TIME_YEAR = 13             'ครั้งที่/ปี
Private Const CONST_NO = 14                    'ลำดับที่

Private lngTextHeight As Long
Private mblLastPage As Boolean
Private mSumFlagConfY As Double
Private mSumFlagConfN As Double
Private Const mCaseAll = "A"

Private Const CONST_TITLE_FLAG_Y_DESC = "เฉพาะที่จำหน่ายแล้ว"
Private Const CONST_TITLE_FLAG_N_DESC = "เฉพาะที่ยังไม่จำหน่าย"
Private mTitleReportFlagDesc As String




Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set mPara = New Collection
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

If Not mPara Is Nothing Then Set mPara = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
   Call mPara.Add(Item, Key)
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)

End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle

Dim i As Long
For i = 1 To mPara.count
    mPara.Remove i
Next
Set mPara = Nothing
Set mPara = New Collection

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean

End Function

Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

If mVSP Is Nothing Then GoTo BEFORE_EXIT
clsReport_Previews = preview_report(ErrCode)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(ErrCode As Long) As Boolean

End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
   Set mVSP = RHS
End Property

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
   Call gErrhandler.LogError(MODULE_NAME, "SET_FormatPage")
   Err.Raise gErrhandler.LastErrNo, "SET_FormatPage", gErrhandler.LastErrMsg
End Sub

Private Function preview_report(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long, iNoCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long

Dim in_SERVICE_OPTION As String
Dim in_BUDGET_EQUIP_TYPE As String
Dim in_BUDGET_YEAR As String
Dim in_TIMES_NO As String
Dim in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String
Dim in_ORG_CODE_SCODE_FROM As String
Dim in_ORG_CODE_SCODE_TO As String
Dim in_FLAG_CONFIRM_DISPOSAL As String

Dim out_ROW_COUNT As String
Dim out_COL_COUNT As String
Dim out_ORG_CODE_SCODE As String
Dim out_ORG_NAME As String
Dim out_DOH_NO As String
Dim out_EQ_TYPE_NAME As String
Dim out_EQ_MAKE_MODEL_NAME As String
Dim out_CHASSIS_NUM As String
Dim out_ENGINE_NUM As String
Dim out_TIMES_NO As String
Dim out_BUDGET_YEAR As String
Dim out_APPROVE_DATE As String
Dim out_FLAG_CONFIRM_DISPOSAL As String
Dim out_DISPOSAL_METHOD_NAME As String

Dim lng_ORG_CODE_SCODE As Long
Dim lng_ORG_NAME As Long
Dim lng_DOH_NO As Long
Dim lng_EQ_TYPE_NAME As Long
Dim lng_EQ_MAKE_MODEL_NAME As Long
Dim lng_CHASSIS_NUM As Long
Dim lng_ENGINE_NUM As Long
Dim lng_TIMES_NO As Long
Dim lng_BUDGET_YEAR As Long
Dim lng_APPROVE_DATE As Long
Dim lng_FLAG_CONFIRM_DISPOSAL As Long
Dim lng_DISPOSAL_METHOD_NAME As Long
Dim mServiceName As String
Dim blnEOF As Boolean

   lng_ORG_CODE_SCODE = 1
   lng_ORG_NAME = 1
   lng_DOH_NO = 1
   lng_EQ_TYPE_NAME = 1
   lng_EQ_MAKE_MODEL_NAME = 1
   lng_CHASSIS_NUM = 1
   lng_ENGINE_NUM = 1
   lng_TIMES_NO = 1
   lng_BUDGET_YEAR = 1
   lng_APPROVE_DATE = 1
   lng_FLAG_CONFIRM_DISPOSAL = 1
   lng_DISPOSAL_METHOD_NAME = 1

   preview_report = False

   in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
   in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
   in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
   in_ORG_CODE_SCODE_FROM = Trim$(Replace(mPara("ORG_CODE_SCODE_FROM"), "-", ""))
   in_ORG_CODE_SCODE_TO = Trim$(Replace(mPara("ORG_CODE_SCODE_TO"), "-", ""))
   in_FLAG_CONFIRM_DISPOSAL = Trim$(mPara("FLAG_CONFIRM_DISPOSAL"))
   If Not (Trim$(mPara("TIMES_NO")) = "") Then
      in_TIMES_NO = Trim$(mPara("TIMES_NO"))
   End If
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then  ' หน่วยงาน
      in_SERVICE_OPTION = "1"
   Else
      in_SERVICE_OPTION = "2"
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_FROM", in_ORG_CODE_SCODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_TO", in_ORG_CODE_SCODE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FLAG_CONFIRM_DISPOSAL", in_FLAG_CONFIRM_DISPOSAL) Then GoTo BEFORE_EXIT
   If in_TIMES_NO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TIMES_NO", in_TIMES_NO) Then GoTo BEFORE_EXIT
   End If
   
   
   mServiceName = "E8_RepEMSR819"
   If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   If mPara("FLAG_CONFIRM_DISPOSAL") = mCaseAll Then
      mTitleReportFlagDesc = ""
   ElseIf mPara("FLAG_CONFIRM_DISPOSAL") = FLAG_Y Then
      mTitleReportFlagDesc = "( " & CONST_TITLE_FLAG_Y_DESC & " )"
   ElseIf mPara("FLAG_CONFIRM_DISPOSAL") = FLAG_N Then
      mTitleReportFlagDesc = "( " & CONST_TITLE_FLAG_N_DESC & " )"
   End If
   
   out_ROW_COUNT = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   out_COL_COUNT = val(SASDGetValue(gSaSc, rcode, "COL_COUNT"))
   out_ORG_CODE_SCODE = SASDGetValue(gSaSc, rcode, "ORG_CODE_SCODE")
   out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
   out_EQ_MAKE_MODEL_NAME = SASDGetValue(gSaSc, rcode, "EQ_MAKE_MODEL_NAME")
   out_CHASSIS_NUM = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
   out_ENGINE_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_NUM")
   out_TIMES_NO = SASDGetValue(gSaSc, rcode, "TIMES_NO")
   out_BUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   out_APPROVE_DATE = SASDGetValue(gSaSc, rcode, "APPROVE_DATE")
   out_FLAG_CONFIRM_DISPOSAL = SASDGetValue(gSaSc, rcode, "FLAG_CONFIRM_DISPOSAL")
   out_DISPOSAL_METHOD_NAME = SASDGetValue(gSaSc, rcode, "DISPOSAL_METHOD_NAME")
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim mReport(1) As TypeMachine


   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 12 'G_FONTSIZEDETAIL
   mVSP.FontBold = G_FONTBOLDDETAIL
   
   For i = 1 To val(out_ROW_COUNT)
      pData(CONST_ORG_CODE_SCODE) = Format(Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF)), "###-##")
      
      pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      
      pData(CONST_DOH_NO) = Format_Machine(Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF)), True)
      
      pData(CONST_EQ_TYPE_NAME) = Trim$(GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF))
      pData(CONST_EQ_MAKE_MODEL_NAME) = Trim$(GetParam(out_EQ_MAKE_MODEL_NAME, lng_EQ_MAKE_MODEL_NAME, blnEOF))
      pData(CONST_CHASSIS_NUM) = Trim$(GetParam(out_CHASSIS_NUM, lng_CHASSIS_NUM, blnEOF))
      pData(CONST_ENGINE_NUM) = Trim$(GetParam(out_ENGINE_NUM, lng_ENGINE_NUM, blnEOF))
      
      pData(CONST_TIMES_NO) = Trim$(GetParam(out_TIMES_NO, lng_TIMES_NO, blnEOF))            'รวมกับ BUDGET_YEAR
      pData(CONST_BUDGET_YEAR) = Trim$(GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF))   'รวมกับ TIME_NO
      pData(CONST_TIME_YEAR) = pData(CONST_TIMES_NO) & "/" & pData(CONST_BUDGET_YEAR)
      
      pData(CONST_APPROVE_DATE) = ThaiDate(Trim$(GetParam(out_APPROVE_DATE, lng_APPROVE_DATE, blnEOF)), True)
      If Trim$(GetParam(out_FLAG_CONFIRM_DISPOSAL, lng_FLAG_CONFIRM_DISPOSAL, blnEOF)) = "Y" Then
         pData(CONST_FLAG_CONFIRM_DISPOSAL) = "จำหน่าย"
         mSumFlagConfY = mSumFlagConfY + 1
      Else
         pData(CONST_FLAG_CONFIRM_DISPOSAL) = "ยังไม่จำหน่าย"
         mSumFlagConfN = mSumFlagConfN + 1
      End If
      pData(CONST_DISPOSAL_METHOD_NAME) = Trim$(GetParam(out_DISPOSAL_METHOD_NAME, lng_DISPOSAL_METHOD_NAME, blnEOF))
      pData(CONST_EQ_TYPE_CODE) = Left$(pData(CONST_DOH_NO), 2)
      
      
      If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
         If Trim$(pData(CONST_ORG_CODE_SCODE)) <> Trim$(mReport(1).ORG_CODE_SCODE) Then
            iNoCount = 0
         End If
      Else  ' ประเภท
         If Trim$(pData(CONST_EQ_TYPE_CODE)) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
            iNoCount = 0
         End If
      End If

      iNoCount = iNoCount + 1
      pData(CONST_NO) = iNoCount
   
      Call GetData(pData)
      Call PrintDetail(i)
      
   Next
   
   Dim TmpPenWidth As Integer
   
   TmpPenWidth = mVSP.PenWidth
   
   mVSP.PenWidth = 15
   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE_ORG, 1, 7)
   
   If mPara("FLAG_CONFIRM_DISPOSAL") = mCaseAll Then
      Call PrintTotal("รวม จำหน่าย", mSumFlagConfY)
      Call PrintTotal("รวม ยังไม่จำหน่าย", mSumFlagConfN)
   ElseIf mPara("FLAG_CONFIRM_DISPOSAL") = FLAG_Y Then
      Call PrintTotal("รวม จำหน่าย", mSumFlagConfY)
   ElseIf mPara("FLAG_CONFIRM_DISPOSAL") = FLAG_N Then
      Call PrintTotal("รวม ยังไม่จำหน่าย", mSumFlagConfN)
   End If
   
   Call DrawLineHorizonSpecial(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE_ORG, 1, 7)
   mVSP.PenWidth = TmpPenWidth

   mblLastPage = True
   
   mVSP.EndDoc
Call PrintOverlayPageNo(mVSP, , mOverleyY)

preview_report = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   Err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function


Private Sub PrintTotal(sText As String, sumDOHByFlag As Double)
On Error GoTo ErrHandle


Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sDetail As String

   With mVSP
   
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12
      .FontBold = G_FONTBOLDDETAIL
      
      
      
      If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
         sDetail = "||" & sText & "|" & Format$(sumDOHByFlag, "#,##0")
         If mPara("FLAG_CONFIRM_DISPOSAL") = mCaseAll Then 'All
            sDetail = sDetail & "|คัน||"
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE_ORG, "", sDetail, mCol, , , , , , True)
         Else
            sDetail = sDetail & "|คัน|"
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE_ORG2, "", sDetail, mCol, , , , , , True)
         End If
      Else
         sDetail = "|||" & sText & "|" & Format$(sumDOHByFlag, "#,##0")
         If mPara("FLAG_CONFIRM_DISPOSAL") = mCaseAll Then 'All
            sDetail = sDetail & "|คัน||"
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ, "", sDetail, mCol, , , , , , True)
         Else
            sDetail = sDetail & "|คัน|"
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ2, "", sDetail, mCol, , , , , , True)
         End If
      End If
      
      .FontSize = lngFSize
      .FontBold = blnFBold
      .TableBorder = tblBorder
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub


Private Sub PrintDetail(ByVal Index As Long)
On Error GoTo ErrHandle

Dim sCaption As String
Dim sDetail As String

   With mVSP
   
   If .currentY > (.PageHeight - (.MarginBottom + 1000)) Then
      .NewPage
   End If
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      sCaption = mReport(1).ORG_CODE_SCODE & " " & mReport(1).Org_Name
      
      If mPara("FLAG_CONFIRM_DISPOSAL") = mCaseAll Then 'All
'         If Index > 1 Then
'            If mReport(1).FLAG_CONFIRM_DISPOSAL <> mReport(0).FLAG_CONFIRM_DISPOSAL Then
'               Call .NewPage
'            End If
'         End If
      
         sDetail = mReport(1).No & "|" & mReport(1).DOH_NO
         sDetail = sDetail & "|" & mReport(1).EQ_MAKE_MODEL_NAME
         sDetail = sDetail & "|" & mReport(1).TIME_YEAR & "|" & mReport(1).APPROVE_DATE
         sDetail = sDetail & "|" & mReport(1).FLAG_CONFIRM_DISPOSAL & "|" & mReport(1).DISPOSAL_METHOD_NAME
         If mReport(1).ORG_CODE_SCODE <> mReport(0).ORG_CODE_SCODE Then
            Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol, , , , , , True)
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE_ORG, "", sDetail, mCol, , , , , , True)
         Else
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE_ORG, "", sDetail, mCol, , , , , , True)
         End If
      Else
         sDetail = mReport(1).No & "|" & mReport(1).DOH_NO
         sDetail = sDetail & "|" & mReport(1).EQ_MAKE_MODEL_NAME
         sDetail = sDetail & "|" & mReport(1).TIME_YEAR & "|" & mReport(1).APPROVE_DATE
         sDetail = sDetail & "|" & mReport(1).DISPOSAL_METHOD_NAME
         If mReport(1).ORG_CODE_SCODE <> mReport(0).ORG_CODE_SCODE Then
            Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol, , , , , , True)
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE_ORG2, "", sDetail, mCol, , , , , , True)
         Else
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE_ORG2, "", sDetail, mCol, , , , , , True)
         End If
      End If
      
   Else
      sCaption = mReport(1).EQ_TYPE_CODE & " " & mReport(1).EQ_TYPE_NAME
      
      If mPara("FLAG_CONFIRM_DISPOSAL") = mCaseAll Then  'All
      
'         If Index > 1 Then
'            If mReport(1).FLAG_CONFIRM_DISPOSAL <> mReport(0).FLAG_CONFIRM_DISPOSAL Then
'               Call .NewPage
'            End If
'         End If
      
         sDetail = mReport(1).No & "|" & mReport(1).DOH_NO & "|" & mReport(1).ORG_CODE_SCODE
         sDetail = sDetail & "|" & mReport(1).EQ_MAKE_MODEL_NAME
         sDetail = sDetail & "|" & mReport(1).TIME_YEAR & "|" & mReport(1).APPROVE_DATE
         sDetail = sDetail & "|" & mReport(1).FLAG_CONFIRM_DISPOSAL & "|" & mReport(1).DISPOSAL_METHOD_NAME
         If mReport(1).EQ_TYPE_CODE <> mReport(0).EQ_TYPE_CODE Then
            Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol, , , , , , True)
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ, "", sDetail, mCol, , , , , , True)
         Else
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ, "", sDetail, mCol, , , , , , True)
         End If
      Else
         sDetail = mReport(1).No & "|" & mReport(1).DOH_NO & "|" & mReport(1).ORG_CODE_SCODE
         sDetail = sDetail & "|" & mReport(1).EQ_MAKE_MODEL_NAME
         sDetail = sDetail & "|" & mReport(1).TIME_YEAR & "|" & mReport(1).APPROVE_DATE
         sDetail = sDetail & "|" & mReport(1).DISPOSAL_METHOD_NAME
         If mReport(1).EQ_TYPE_CODE <> mReport(0).EQ_TYPE_CODE Then
            Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol, , , , , , True)
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ2, "", sDetail, mCol, , , , , , True)
         Else
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ2, "", sDetail, mCol, , , , , , True)
         End If

      End If
   End If
   
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub GetData(pData() As String)
On Error GoTo ErrHandle
   
   mReport(0).No = mReport(1).No
   mReport(0).ORG_CODE_SCODE = mReport(1).ORG_CODE_SCODE
   mReport(0).Org_Name = mReport(1).Org_Name
   mReport(0).DOH_NO = mReport(1).DOH_NO
   mReport(0).EQ_TYPE_NAME = mReport(1).EQ_TYPE_NAME
   mReport(0).EQ_MAKE_MODEL_NAME = mReport(1).EQ_MAKE_MODEL_NAME
   mReport(0).CHASSIS_NUM = mReport(1).CHASSIS_NUM
   mReport(0).ENGINE_NUM = mReport(1).ENGINE_NUM
   mReport(0).TIME_YEAR = mReport(1).TIME_YEAR
   mReport(0).APPROVE_DATE = mReport(1).APPROVE_DATE
   mReport(0).FLAG_CONFIRM_DISPOSAL = mReport(1).FLAG_CONFIRM_DISPOSAL
   mReport(0).DISPOSAL_METHOD_NAME = mReport(1).FLAG_CONFIRM_DISPOSAL
   mReport(0).EQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
   
   mReport(1).No = pData(CONST_NO)
   mReport(1).ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   mReport(1).Org_Name = pData(CONST_ORG_NAME)
   mReport(1).DOH_NO = pData(CONST_DOH_NO)
   mReport(1).EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
   mReport(1).EQ_MAKE_MODEL_NAME = pData(CONST_EQ_MAKE_MODEL_NAME)
   mReport(1).CHASSIS_NUM = pData(CONST_CHASSIS_NUM)
   mReport(1).ENGINE_NUM = pData(CONST_ENGINE_NUM)
   mReport(1).TIME_YEAR = pData(CONST_TIME_YEAR)
   mReport(1).APPROVE_DATE = pData(CONST_APPROVE_DATE)
   mReport(1).FLAG_CONFIRM_DISPOSAL = pData(CONST_FLAG_CONFIRM_DISPOSAL)
   mReport(1).DISPOSAL_METHOD_NAME = pData(CONST_DISPOSAL_METHOD_NAME)
   mReport(1).EQ_TYPE_CODE = pData(CONST_EQ_TYPE_CODE)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeaderReport()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String
Dim sCaption3 As String, sCaption4 As String
Dim sHeader As String
Dim StartCurX As Long
Dim StartCurY As Long

StartCurX = 752
StartCurY = 720
sCaption1 = "รายงานสรุปผลการจำหน่ายเครื่องจักรกลและวิธีการจำหน่ายเครื่องจักรกล"
sCaption2 = "หน้าที่ " & mVSP.CurrentPage
If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ในเงินทุน
   sCaption3 = "เครื่องจักรกล" & gBudgetEquipType.NonGov_Desc & vbCrLf & mTitleReportFlagDesc
Else
   sCaption3 = "เครื่องจักรกล" & gBudgetEquipType.Gov_Desc & vbCrLf & mTitleReportFlagDesc
End If

sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
With mVSP
      
     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder
     
     .TableBorder = tbAll
     
      mOverleyY = .currentY
      Call PrintHeaderGlobal(mVSP, sCaption1, sCaption3, GetServerUserDate(True), , , , "<28|^44|>28" & VSP_NEW_LINE)
           
'     .FontName = G_FONTNAMETOP
'     .FontSize = G_FONTSIZETOP  ' 16
'     .TableBorder = tbNone
'     '=================  New Line ==================
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .currentX = StartCurX       'กำหนดจุดเริ่มต้นของ x
'     .currentY = StartCurY       'กำหนดจุดเริ่มต้นของ y
'     .Text = sCaption1
'     .FontSize = G_FONTSIZEHEADER  '14
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption2 & vbCrLf
'     '=================  New Line ==================
'     .FontSize = G_FONTSIZETOP  ' 16
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption3
'     .FontSize = G_FONTSIZEHEADER  '14
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption4 & vbCrLf
'
'      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "|", mCol, , , , , , True)
      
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

Private Sub PrintHeaderCondition()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String, sCaption3 As String
Dim sHeader As String

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   
   .TableBorder = tbNone
   .FontSize = G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   
   sCaption1 = "เงื่อนไข   : ศูนย์เครื่องจักรกล จาก : " & Format(Trim$(mPara("ORG_CODE_SCODE_FROM")), "###-##") & " " & Trim$(mPara("ORG_NAME_FROM"))
   sCaption1 = sCaption1 & " ถึง " & Format(Trim$(mPara("ORG_CODE_SCODE_TO")), "###-##") & " " & Trim$(mPara("ORG_NAME_TO"))
   sCaption2 = "              : รหัสประเภทเครื่องจักรกล จาก : " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & " " & Trim$(mPara("EQ_NAME_FROM"))
   sCaption2 = sCaption2 & " ถึง " & Trim$(mPara("EQ_TYPE_CODE_TO")) & " " & Trim$(mPara("EQ_NAME_TO"))

   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      sCaption3 = "แบ่งตาม : ศูนย์เครื่องจักรกล"
   Else
      sCaption3 = "แบ่งตาม : รหัสประเภทเครื่องจักรกล"
   End If
   
   Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption1 & "|", mCol, , , , , , True)
   Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption2 & "|", mCol, , , , , , True)
   Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption3 & "|", mCol, , , , , , True)
   
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder

End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderCondition")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderCondition", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption As String
Dim sCaption2 As String
Dim i As Long

   sCaption = "|ยี่ห้อ/รุ่น|ครั้งที่/ปี|วันที่อนุมัติ|จำหน่าย/ยังไม่จำหน่าย|เหตุผล"
   sCaption2 = "|ยี่ห้อ/รุ่น|ครั้งที่/ปี|วันที่อนุมัติ|เหตุผล"
   
   
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   .FontBold = False
   .FontSize = 12
   .TableBorder = tbAll
   
   If Trim$(mPara("TYPE")) = "TYPE_ORG" Then
      
      .StartTable
      
      If mPara("FLAG_CONFIRM_DISPOSAL") = mCaseAll Then 'All
         sCaption = "ลำดับ ที่|หมายเลขเครื่องจักรกล" & sCaption
         Call .AddTable(CONST_FORMAT_TABLE_ORG, "", sCaption, mCol, , , , , , True)
         Call .AddTable(CONST_FORMAT_TABLE_ORG, "", "|||||||", mCol, , , , , , True)
         For i = 1 To 7
            Call .TableCell(2, tcRowSpan, 1, i, 2, i)
         Next
         Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 7)
      Else
         sCaption2 = "ลำดับ ที่|หมายเลขเครื่องจักรกล" & sCaption2
         Call .AddTable(CONST_FORMAT_TABLE_ORG2, "", sCaption2, mCol, , , , , , True)
         Call .AddTable(CONST_FORMAT_TABLE_ORG2, "", "||||||", mCol, , , , , , True)
         For i = 1 To 6
            Call .TableCell(2, tcRowSpan, 1, i, 2, i)
         Next
         Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 6)
      End If
      
      
      .EndTable
   Else
      sCaption = "ลำดับ ที่|หมายเลขเครื่องจักรกล|หน่วย   งาน" & sCaption
      .StartTable
      
      If mPara("FLAG_CONFIRM_DISPOSAL") = mCaseAll Then 'All
         Call .AddTable(CONST_FORMAT_TABLE_EQ, "", sCaption, mCol, , , , , , True)
         Call .AddTable(CONST_FORMAT_TABLE_EQ, "", "|||||||", mCol, , , , , , True)
         For i = 1 To 8
            Call .TableCell(2, tcRowSpan, 1, i, 2, i)
         Next
         Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 8)
      Else
         Call .AddTable(CONST_FORMAT_TABLE_EQ2, "", sCaption, mCol, , , , , , True)
         Call .AddTable(CONST_FORMAT_TABLE_EQ2, "", "|||||||", mCol, , , , , , True)
         For i = 1 To 7
            Call .TableCell(2, tcRowSpan, 1, i, 2, i)
         Next
         Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 7)
      End If
      
      
      .EndTable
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
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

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
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg

End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
   If mVSP.SaveFile Then
      If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If
End If

If Not mCancelPrintHeaderReport Then
   Call PrintHeaderReport
   Call PrintHeaderCondition
End If

If Not mCancelPrintHeaderTable Then
   Call PrintHeaderTable
End If

'Call PrintFooter

If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

   With mVSP
   
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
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
      
      .FontSize = lngFSize
      .FontBold = blnFBold
      .TableBorder = tblBorder
      
      
   End With
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintFooter")
   Err.Raise gErrhandler.LastErrNo, "PrintFooter", gErrhandler.LastErrMsg
End Sub

