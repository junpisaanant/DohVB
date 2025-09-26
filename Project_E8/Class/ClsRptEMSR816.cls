VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR816"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR816"
Private Const SCREEN_ID As String = "EMSR816"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private mDefineAge As String
Private Const CONST_FORMAT_HEADER_REPORT = "<90|>10" & VSP_NEW_LINE
Private mOverleyY As Double
'Private Const CONST_FORMAT_TABLE = "^6|^12|^25|^20|^15|^12|^13|^10|^8|^9|^9|^12|^10|^10|^24|^12;"
'Private Const CONST_FORMAT_DETAIL_TABLE = "^6|^12|<25|<20|^15|>12|>13|>10|>8|>9|>9|>12|>10|^10|<24|<12;"

'Private Const CONST_FORMAT_HEADER_TABLE = "^2|^4|^5|^4|^4|^5|^5|^5|^2|^2|^2|^5|^5|^3|^3|^7|^3;"
'Private Const CONST_FORMAT_DETAIL_TABLE = "^2|^4|^5|^4|^4|>5|>5|>5|^2|^2|^2|>5|>5|^3|^3|^7|^3;"

Private Const CONST_FORMAT_HEADER_TABLE_EQ_TYPE_1 = "^2|^4|^3|^6|^4|^4|^2|^2|^2|>2|<4|^3|^3|^5|^3" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE_EQ_TYPE_2 = "^2|^4|^3|^6|^4|^4|^2|^2|^2|^2|^4|^3|^3|^5|^3" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE_EQ_TYPE = "^2|^4|^3|<6|>4|>4|^2|^2|^2|^2|>4|^3|>3|<5|^3" & VSP_NEW_LINE

                                          
Private Type TypeMachine
   No As String                     'ลำดับที่
   DOH_NO As String                 'หมายเลขเครื่องจักรส่วนบริหารเครื่องจักร
   EQ_MAKE_MODEL_NAME As String     'ยี่ห้อ - รุ่น
   CHASSIS_NUM As String            'หมายเลขคัชชีส์
   ENGINE_NUM As String             'หมายเลขเครื่องยนต์
   PURCHASE_AMOUNT As String        'ราคาซื้อหรือได้มา
   EQUIP_VALUE As String            'ราคาปัจจุบันตามมาตราฐานสำนักงบ
   SUM_AMOUNT  As String            'ประเมินค่าซ่อม
   EQ_IND_ID As String              'ดัชนีสภาพตาม จน.
   DEFINE_WORK_YEAR As String       'อายุการใช้งานมาตราฐาน
   REAL_LIFE As String              'ใช้งานมาแล้ว
   ESTIMATE_VALUE As String         'ประเมินมูลค่าตามสภาพเป็นจริง
   EXPENSE_LAST_YEAR As String      'ค่าซ่อมปีสุดท้าย
   FLAG_CAN_OPERATE As String       'สามารถปฎิบัตงานได้/ไม่ได้
   REASON_DISPOSAL_NAME As String   'เหตุผลที่ระงับ
   ORG_CODE_SCODE As String         'รหัสหน่วยงาน
   Org_Name As String               'ชื่อหน่วยงาน
   EQ_TYPE_NAME As String           'ชื่อเครื่องจักรกล
   EQ_TYPE_CODE As String           'รหัสเครื่องจักรกล
   DISPOSAL_TYPE As String          'ประเภทการอนุมัติ
   REPAIR_YEAR As String
   REPAIR_AMT As String
End Type

Private mReport() As TypeMachine

Private Const CONST_COL_COUNT = 22
Private Const CONST_NO = 0                      'ลำดับที่
Private Const CONST_DOH_NO = 1                  'หมายเลขเครื่องจักรส่วนบริหารเครื่องจักร
Private Const CONST_EQ_MAKE_MODEL_NAME = 2      'ยี่ห้อ - รุ่น
Private Const CONST_CHASSIS_NUM = 3             'หมายเลขคัชชีส์
Private Const CONST_ENGINE_NUM = 4              'หมายเลขเครื่องยนต์
Private Const CONST_PURCHASE_AMOUNT = 5         'ราคาซื้อหรือได้มา
Private Const CONST_EQUIP_VALUE = 6             'ราคาปัจจุบันตามมาตราฐานสำนักงบ
Private Const CONST_SUM_AMOUNT = 7              'ประเมินค่าซ่อม
Private Const CONST_EQ_IND_ID = 8               'ดัชนีสภาพตาม จน.
Private Const CONST_DEFINE_WORK_YEAR = 9        'อายุการใช้งานมาตราฐาน
Private Const CONST_REAL_LIFE = 10              'ใช้งานมาแล้ว
Private Const CONST_ESTIMATE_VALUE = 11         'ประเมินมูลค่าตามสภาพเป็นจริง
Private Const CONST_EXPENSE_LAST_YEAR = 12      'ค่าซ่อมปีสุดท้าย
Private Const CONST_FLAG_CAN_OPERATE = 13       'สามารถปฎิบัตงานได้/ไม่ได้
Private Const CONST_REASON_DISPOSAL_NAME = 14   'เหตุผลที่ระงับ
Private Const CONST_ORG_CODE_SCODE = 15        'รหัสหน่วยงาน
Private Const CONST_ORG_NAME = 16               'ชื่อหน่วยงาน
Private Const CONST_EQ_TYPE_NAME = 17           'ชื่อเครื่องจักรกล
Private Const CONST_EQ_TYPE_CODE = 18           'รหัสเครื่องจักรกล
Private Const CONST_DISPOSAL_TYPE = 19          'ประเภทการอนุมัติ
Private Const CONST_REPAIR_YEAR = 20
Private Const CONST_REPAIR_AMT = 21

Private mblLastPage As Boolean
Private mOrgName As String
Private mOrgCode As String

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
   .Orientation = orLandscape
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .MarginLeft = 350 'G_MARGINLEFT
   .MarginRight = 350 'G_MARGINRIGHT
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
Dim iNoCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim mServiceName As String
Dim blnEOF As Boolean

Dim in_SERVICE_OPTION As String
Dim in_BUDGET_EQUIP_TYPE As String
Dim in_BUDGET_YEAR As String
Dim in_TIMES_NO As String
Dim in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String
Dim in_ORG_CODE_SCODE_FROM As String
Dim in_ORG_CODE_SCODE_TO As String
Dim in_DISPOSAL_TYPE As String

Dim out_ROW_COUNT As String
Dim out_COL_COUNT As String
Dim out_ORG_CODE_SCODE As String
Dim out_DOH_NO As String
Dim out_EQ_MAKE_MODEL_NAME As String
Dim out_CHASSIS_NUM As String
Dim out_ENGINE_NUM As String
Dim out_PURCHASE_AMOUNT As String
Dim out_EQUIP_VALUE As String
Dim out_SUM_AMOUNT As String
Dim out_EQ_IND_ID As String
Dim out_DEFINE_WORK_YEAR As String
Dim out_REAL_LIFE As String
Dim out_ESTIMATE_VALUE As String
Dim out_EXPENSE_LAST_YEAR As String
Dim out_RENT_LAST_YEAR As String
Dim out_UTL_LAST_YEAR As String
Dim out_REASON_DISPOSAL_NAME As String
Dim out_FLAG_CAN_OPERATE As String
Dim out_ORG_NAME As String
Dim out_EQ_TYPE_NAME As String
Dim out_EQ_CAP_NAME As String
Dim out_DISPOSAL_TYPE As String
Dim out_REPAIR_YEAR As String, out_REPAIR_AMT As String

Dim lng_ROW_COUNT As Long
Dim lng_COL_COUNT As Long
Dim lng_ORG_CODE_SCODE As Long
Dim lng_DOH_NO As Long
Dim lng_EQ_MAKE_MODEL_NAME As Long
Dim lng_CHASSIS_NUM As Long
Dim lng_ENGINE_NUM As Long
Dim lng_PURCHASE_AMOUNT As Long
Dim lng_EQUIP_VALUE As Long
Dim lng_SUM_AMOUNT As Long
Dim lng_EQ_IND_ID As Long
Dim lng_DEFINE_WORK_YEAR As Long
Dim lng_REAL_LIFE As Long
Dim lng_ESTIMATE_VALUE As Long
Dim lng_EXPENSE_LAST_YEAR As Long
Dim lng_RENT_LAST_YEAR As Long
Dim lng_UTL_LAST_YEAR As Long
Dim lng_REASON_DISPOSAL_NAME As Long
Dim lng_FLAG_CAN_OPERATE As Long
Dim lng_ORG_NAME As Long
Dim lng_EQ_TYPE_NAME As Long
Dim lng_EQ_CAP_NAME As Long
Dim lng_DISPOSAL_TYPE As Long
Dim lng_REPAIR_YEAR As Long, lng_REPAIR_AMT As Long
   
   lng_REPAIR_YEAR = 1
   lng_REPAIR_AMT = 1
   lng_ROW_COUNT = 1
   lng_COL_COUNT = 1
   lng_ORG_CODE_SCODE = 1
   lng_DOH_NO = 1
   lng_EQ_TYPE_NAME = 1
   lng_EQ_CAP_NAME = 1
   lng_EQ_MAKE_MODEL_NAME = 1
   lng_CHASSIS_NUM = 1
   lng_ENGINE_NUM = 1
   lng_PURCHASE_AMOUNT = 1
   lng_EQUIP_VALUE = 1
   lng_SUM_AMOUNT = 1
   lng_EQ_IND_ID = 1
   lng_DEFINE_WORK_YEAR = 1
   lng_REAL_LIFE = 1
   lng_ESTIMATE_VALUE = 1
   lng_EXPENSE_LAST_YEAR = 1
   lng_RENT_LAST_YEAR = 1
   lng_UTL_LAST_YEAR = 1
   lng_REASON_DISPOSAL_NAME = 1
   lng_FLAG_CAN_OPERATE = 1
   lng_ORG_NAME = 1
   lng_EQ_TYPE_NAME = 1
   lng_EQ_CAP_NAME = 1
   lng_DISPOSAL_TYPE = 1
   
   preview_report = False

   in_SERVICE_OPTION = Trim$(mPara("SERVICE_OPTION"))
   in_TIMES_NO = Trim$(mPara("TIMES_NO"))
   in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
   If (Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "") And (Trim$(mPara("EQ_TYPE_CODE_TO")) <> "") Then
      in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
      in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
   End If
   If (Trim$(mPara("ORG_CODE_SCODE_FROM")) <> gConstOrgFormat) And (Trim$(mPara("ORG_CODE_SCODE_TO")) <> gConstOrgFormat) Then
      in_ORG_CODE_SCODE_FROM = Replace(Trim$(mPara("ORG_CODE_SCODE_FROM")), "-", "")
      in_ORG_CODE_SCODE_TO = Replace(Trim$(mPara("ORG_CODE_SCODE_TO")), "-", "")
   End If
   If Trim$(mPara("DISPOSAL_TYPE")) <> "0" Then
      in_DISPOSAL_TYPE = Trim$(mPara("DISPOSAL_TYPE"))
   End If
   
   If Not GetDefineAge Then GoTo BEFORE_EXIT

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TIMES_NO", in_TIMES_NO) Then GoTo BEFORE_EXIT
   If in_EQ_TYPE_CODE_FROM <> "" And in_EQ_TYPE_CODE_TO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   If in_ORG_CODE_SCODE_FROM <> "" And in_ORG_CODE_SCODE_TO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_FROM", in_ORG_CODE_SCODE_FROM) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_TO", in_ORG_CODE_SCODE_TO) Then GoTo BEFORE_EXIT
   End If
   If in_DISPOSAL_TYPE <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_TYPE", in_DISPOSAL_TYPE) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "FLAG_BEF_AFT", "2") Then GoTo BEFORE_EXIT
   
   mServiceName = "E8_RepEMSR806"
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
   
   out_ROW_COUNT = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   out_COL_COUNT = val(SASDGetValue(gSaSc, rcode, "COL_COUNT"))
   out_ORG_CODE_SCODE = SASDGetValue(gSaSc, rcode, "ORG_CODE_SCODE")
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
   out_EQ_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
   out_EQ_MAKE_MODEL_NAME = SASDGetValue(gSaSc, rcode, "EQ_MAKE_MODEL_NAME")
   out_CHASSIS_NUM = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
   out_ENGINE_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_NUM")
   out_PURCHASE_AMOUNT = SASDGetValue(gSaSc, rcode, "PURCHASE_AMOUNT")
   out_EQUIP_VALUE = SASDGetValue(gSaSc, rcode, "EQUIP_VALUE")
   out_SUM_AMOUNT = SASDGetValue(gSaSc, rcode, "SUM_AMOUNT")
   out_EQ_IND_ID = SASDGetValue(gSaSc, rcode, "EQ_IND_ID")
   out_DEFINE_WORK_YEAR = SASDGetValue(gSaSc, rcode, "DEFINE_WORK_YEAR")
   out_REAL_LIFE = SASDGetValue(gSaSc, rcode, "REAL_LIFE")
   out_ESTIMATE_VALUE = SASDGetValue(gSaSc, rcode, "ESTIMATE_VALUE")
   out_EXPENSE_LAST_YEAR = SASDGetValue(gSaSc, rcode, "EXPENSE_LAST_YEAR")
   out_RENT_LAST_YEAR = SASDGetValue(gSaSc, rcode, "RENT_LAST_YEAR")
   out_UTL_LAST_YEAR = SASDGetValue(gSaSc, rcode, "UTL_LAST_YEAR")
   out_REASON_DISPOSAL_NAME = SASDGetValue(gSaSc, rcode, "REASON_DISPOSAL_NAME")
   out_FLAG_CAN_OPERATE = SASDGetValue(gSaSc, rcode, "FLAG_CAN_OPERATE")
   out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
   out_EQ_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
   out_DISPOSAL_TYPE = SASDGetValue(gSaSc, rcode, "DISPOSAL_TYPE")
   out_REPAIR_YEAR = SASDGetValue(gSaSc, rcode, "REPAIR_YEAR")
   out_REPAIR_AMT = SASDGetValue(gSaSc, rcode, "REPAIR_AMT")
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim mReport(1) As TypeMachine


   Call SET_FormatPage
 
 
   mOrgCode = Format_OrgAddress((GetParam(out_ORG_CODE_SCODE, 1, blnEOF)))
   mOrgName = Trim$(GetParam(out_ORG_NAME, 1, blnEOF))
 
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   If val(out_ROW_COUNT) = 0 Then
'      Call PrintHeaderReport("", "")
   End If
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 12 'G_FONTSIZEDETAIL
   mVSP.FontBold = G_FONTBOLDDETAIL

   For i = 1 To val(out_ROW_COUNT)
      pData(CONST_DOH_NO) = Format_Machine(Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF)), True)
      pData(CONST_EQ_MAKE_MODEL_NAME) = Trim$(GetParam(out_EQ_MAKE_MODEL_NAME, lng_EQ_MAKE_MODEL_NAME, blnEOF))
      pData(CONST_CHASSIS_NUM) = Trim$(GetParam(out_CHASSIS_NUM, lng_CHASSIS_NUM, blnEOF))
      pData(CONST_ENGINE_NUM) = Trim$(GetParam(out_ENGINE_NUM, lng_ENGINE_NUM, blnEOF))
      pData(CONST_PURCHASE_AMOUNT) = Format_Number(Trim$(GetParam(out_PURCHASE_AMOUNT, lng_PURCHASE_AMOUNT, blnEOF)))
      pData(CONST_EQUIP_VALUE) = Format_Number(Trim$(GetParam(out_EQUIP_VALUE, lng_EQUIP_VALUE, blnEOF)))
      pData(CONST_SUM_AMOUNT) = Format_Number(Trim$(GetParam(out_SUM_AMOUNT, lng_SUM_AMOUNT, blnEOF)))
      pData(CONST_EQ_IND_ID) = Trim$(GetParam(out_EQ_IND_ID, lng_EQ_IND_ID, blnEOF))
      pData(CONST_DEFINE_WORK_YEAR) = Trim$(GetParam(out_DEFINE_WORK_YEAR, lng_DEFINE_WORK_YEAR, blnEOF))
      pData(CONST_REAL_LIFE) = Trim$(GetParam(out_REAL_LIFE, lng_REAL_LIFE, blnEOF))
      pData(CONST_ESTIMATE_VALUE) = Format_Number(Trim$(GetParam(out_ESTIMATE_VALUE, lng_ESTIMATE_VALUE, blnEOF)))
      pData(CONST_EXPENSE_LAST_YEAR) = Format_Number(Trim$(GetParam(out_EXPENSE_LAST_YEAR, lng_EXPENSE_LAST_YEAR, blnEOF)))
      pData(CONST_FLAG_CAN_OPERATE) = Trim$(GetParam(out_FLAG_CAN_OPERATE, lng_FLAG_CAN_OPERATE, blnEOF))
      If pData(CONST_FLAG_CAN_OPERATE) = "Y" Then
         pData(CONST_FLAG_CAN_OPERATE) = "ได้"
      ElseIf pData(CONST_FLAG_CAN_OPERATE) = "N" Then
         pData(CONST_FLAG_CAN_OPERATE) = "ไม่ได้"
      Else
         pData(CONST_FLAG_CAN_OPERATE) = ""
      End If
      pData(CONST_REASON_DISPOSAL_NAME) = Trim$(GetParam(out_REASON_DISPOSAL_NAME, lng_REASON_DISPOSAL_NAME, blnEOF))
      pData(CONST_ORG_CODE_SCODE) = Format_OrgAddress((GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF)))
      pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(CONST_EQ_TYPE_NAME) = Trim$(GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF))
      pData(CONST_EQ_TYPE_CODE) = Left$(pData(CONST_DOH_NO), 2)
      pData(CONST_DISPOSAL_TYPE) = Trim$(GetParam(out_DISPOSAL_TYPE, lng_DISPOSAL_TYPE, blnEOF))
      pData(CONST_REPAIR_YEAR) = GetParam(out_REPAIR_YEAR, lng_REPAIR_YEAR, blnEOF)
      pData(CONST_REPAIR_AMT) = Format_Number(GetParam(out_REPAIR_AMT, lng_REPAIR_AMT, blnEOF), 2, True)
      
'      If pData(CONST_ORG_CODE_SCODE) <> mReport(1).ORG_CODE_SCODE Xor mReport(1).ORG_CODE_SCODE = "" Then
'         mVSP.NewPage
'         Call PrintHeaderReport(pData(CONST_ORG_NAME), pData(CONST_ORG_CODE_SCODE))
'      Else
'         Call PrintHeaderReport(pData(CONST_ORG_NAME), pData(CONST_ORG_CODE_SCODE))
'      End If
      
      
      If Trim$(pData(CONST_EQ_TYPE_CODE)) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
         iNoCount = 0
      Else
         If Trim$(pData(CONST_DISPOSAL_TYPE)) <> Trim$(mReport(1).DISPOSAL_TYPE) Then
            iNoCount = 0
         Else
            If Trim$(pData(CONST_ORG_CODE_SCODE)) <> Trim$(mReport(1).ORG_CODE_SCODE) Then
               iNoCount = 0
            End If
         End If
      End If


      iNoCount = iNoCount + 1
      pData(CONST_NO) = iNoCount
      Call GetData(pData)
      Call PrintDetail(i)
   Next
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

Private Sub PrintDetail(ByVal Index As Long)
On Error GoTo ErrHandle
Dim sDetail As String
Dim sCaption As String
Dim sDisposal As String

   If mVSP.currentY > (mVSP.PageHeight - (mVSP.MarginBottom + 1200)) Then
      mVSP.NewPage
   Else
      If Index <> 1 Then
         If mReport(1).ORG_CODE_SCODE <> mReport(0).ORG_CODE_SCODE Then
            'Call PrintHeaderReport(mReport(1).Org_Name, mReport(1).ORG_CODE_SCODE)
            mOrgName = mReport(1).Org_Name
            mOrgCode = mReport(1).ORG_CODE_SCODE
            Call mVSP.NewPage
         Else
            'Call PrintHeaderReport(mReport(0).Org_Name, mReport(0).ORG_CODE_SCODE)
            mOrgName = mReport(0).Org_Name
            mOrgCode = mReport(0).ORG_CODE_SCODE
         End If
      End If
   End If

'   sDetail = mReport(1).No & "|" & mReport(1).DOH_NO & "|" & mReport(1).ORG_CODE_SCODE & "|" & mReport(1).EQ_MAKE_MODEL_NAME
'   sDetail = sDetail & "|" & mReport(1).PURCHASE_AMOUNT & "|" & mReport(1).EQUIP_VALUE
'   sDetail = sDetail & "|" & mReport(1).SUM_AMOUNT & "|" & mReport(1).EQ_IND_ID & "|" & mReport(1).DEFINE_WORK_YEAR
'   sDetail = sDetail & "|" & mReport(1).REAL_LIFE & "|" & mReport(1).ESTIMATE_VALUE & "|" & mReport(1).REPAIR_AMT & "|" & mReport(1).REPAIR_YEAR
'   sDetail = sDetail & "|" & mReport(1).FLAG_CAN_OPERATE & "|" & mReport(1).REASON_DISPOSAL_NAME & "|"
   sDetail = mReport(1).No & "|" & mReport(1).DOH_NO & "|" & mReport(1).ORG_CODE_SCODE & "|"
   sDetail = sDetail & mReport(1).EQ_MAKE_MODEL_NAME & "|"
   sDetail = sDetail & Format_Number(mReport(1).PURCHASE_AMOUNT, 2, True) & "|"
   sDetail = sDetail & Format_Number(mReport(1).SUM_AMOUNT, 2, True) & "|"
   sDetail = sDetail & mReport(1).EQ_IND_ID & "|" & mReport(1).DEFINE_WORK_YEAR & "|" & mReport(1).REAL_LIFE & "|"
   If Trim$(mReport(1).REPAIR_YEAR) <> "" Then
      sDetail = sDetail & mReport(1).REPAIR_YEAR & "|" & Format_Number(mReport(1).REPAIR_AMT, 2, True) & "|"
   Else
      sDetail = sDetail & mReport(1).REPAIR_YEAR & "|" & IIf(val(Format_Number(mReport(1).REPAIR_AMT, 2, False)) > 0, Format_Number(mReport(1).REPAIR_AMT, 2, True), "") & "|"
   End If
   sDetail = sDetail & mReport(1).FLAG_CAN_OPERATE & "|" & Format_Number(mReport(1).ESTIMATE_VALUE, 2, True) & "|" & mReport(1).REASON_DISPOSAL_NAME & "|" & VSP_NEW_LINE

   
   
   sCaption = mReport(1).EQ_TYPE_CODE & " " & mReport(1).EQ_TYPE_NAME

   With mVSP
   Select Case Trim$(mPara("DISPOSAL_TYPE"))
      Case "1"
         If mReport(1).DISPOSAL_TYPE = "1" Then
            If mReport(1).EQ_TYPE_CODE <> mReport(0).EQ_TYPE_CODE Then
               Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol, , , , , , True)
               Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, "", sDetail, mCol, , , , , , True)
            Else
               If mReport(1).ORG_CODE_SCODE <> mReport(0).ORG_CODE_SCODE Then
                  Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol, , , , , , True)
                  Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, "", sDetail, mCol, , , , , , True)
               Else
                  Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, "", sDetail, mCol, , , , , , True)
               End If
            End If
         End If
      Case "2"
         If mReport(1).DISPOSAL_TYPE = "2" Then
            If mReport(1).EQ_TYPE_CODE <> mReport(0).EQ_TYPE_CODE Then
               Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol, , , , , , True)
               Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, "", sDetail, mCol, , , , , , True)
            Else
               If mReport(1).ORG_CODE_SCODE <> mReport(0).ORG_CODE_SCODE Then
                  Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol, , , , , , True)
                  Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, "", sDetail, mCol, , , , , , True)
               Else
                  Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, "", sDetail, mCol, , , , , , True)
               End If
            End If
         End If
      Case "3"
         If mReport(1).DISPOSAL_TYPE = "3" Then
            If mReport(1).EQ_TYPE_CODE <> mReport(0).EQ_TYPE_CODE Then
               Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol, , , , , , True)
               Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, "", sDetail, mCol, , , , , , True)
            Else
               If mReport(1).ORG_CODE_SCODE <> mReport(0).ORG_CODE_SCODE Then
                  Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol, , , , , , True)
                  Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, "", sDetail, mCol, , , , , , True)
               Else
                  Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, "", sDetail, mCol, , , , , , True)
               End If
            End If
         End If
      
      Case Else
         If mReport(1).DISPOSAL_TYPE <> mReport(0).DISPOSAL_TYPE Then
            Select Case Trim$(mReport(1).DISPOSAL_TYPE)
               Case "1"
                  sDisposal = "เครื่องจักรกลที่ควรจำหน่ายและที่มีอายุการใช้งานไม่เกิน " & mDefineAge & " เท่าของอายุใช้งานมาตรฐาน"
               Case "2"
                  sDisposal = "เครื่องจักรกลที่ควรจำหน่ายและที่มีอายุการใช้งานเกิน " & mDefineAge & " เท่าของอายุใช้งานมาตรฐาน"
               Case "3"
                  sDisposal = "เครื่องจักรที่ควรระงับ"
            End Select
            .FontSize = 12
            Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sDisposal & "|", mCol, , , , , , True)
            .FontSize = 10
            sCaption = mReport(1).EQ_TYPE_CODE & " " & mReport(1).EQ_TYPE_NAME
            Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol, , , , , , True)
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, "", sDetail, mCol, , , , , , True)
         ElseIf mReport(1).ORG_CODE_SCODE <> mReport(0).ORG_CODE_SCODE Then
            Select Case Trim$(mReport(1).DISPOSAL_TYPE)
               Case "1"
                  sDisposal = "เครื่องจักรกลที่ควรจำหน่ายและที่มีอายุการใช้งานไม่เกิน " & mDefineAge & " เท่าของอายุใช้งานมาตรฐาน"
               Case "2"
                  sDisposal = "เครื่องจักรกลที่ควรจำหน่ายและที่มีอายุการใช้งานเกิน " & mDefineAge & " เท่าของอายุใช้งานมาตรฐาน"
               Case "3"
                  sDisposal = "เครื่องจักรที่ควรระงับ"
            End Select
            .FontSize = 12
            Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sDisposal & "|", mCol, , , , , , True)
            .FontSize = 10
            sCaption = mReport(1).EQ_TYPE_CODE & " " & mReport(1).EQ_TYPE_NAME
            Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol, , , , , , True)
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, "", sDetail, mCol, , , , , , True)
         Else
            If mReport(1).EQ_TYPE_CODE <> mReport(0).EQ_TYPE_CODE Then
               sCaption = mReport(1).EQ_TYPE_CODE & " " & mReport(1).EQ_TYPE_NAME
               Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol, , , , , , True)
               Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, "", sDetail, mCol, , , , , , True)
            Else
               Call .AddTable(CONST_FORMAT_DETAIL_TABLE_EQ_TYPE, "", sDetail, mCol, , , , , , True)
            End If
         End If
            
      End Select
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub
Private Function GetDefineAge() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sYear As String
Dim sMsgThai As String
Dim mServiceName As String
GetDefineAge = False


sYear = Trim$(mPara("BUDGET_YEAR"))

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "FLAG_APPROVE", gMajorStatus) Then GoTo BEFORE_EXIT

'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

mServiceName = "E8_GetDefineAge"
'rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT)
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   sMsgThai = "จำนวนเท่าของอายุการใช้งานมาตรฐาน" & vbNewLine & "กรุณากำหนดจำนวนเท่าของอายุการใช้งานมาตรฐานก่อน"
   Call GetResMsg(0, GetMsg(No_Data_Found, sMsgThai), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

mDefineAge = SASDGetValue(gSaSc, rcode, "DEFINE_AGE")

GetDefineAge = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDefineAge")
   Err.Raise gErrhandler.LastErrNo, "GetDefineAge", gErrhandler.LastErrMsg
End Function
Private Sub GetData(pData() As String)
On Error GoTo ErrHandle

   mReport(0).No = mReport(1).No
   mReport(0).DOH_NO = mReport(1).DOH_NO
   mReport(0).EQ_MAKE_MODEL_NAME = mReport(1).EQ_MAKE_MODEL_NAME
   mReport(0).CHASSIS_NUM = mReport(1).CHASSIS_NUM
   mReport(0).ENGINE_NUM = mReport(1).ENGINE_NUM
   mReport(0).PURCHASE_AMOUNT = mReport(1).PURCHASE_AMOUNT
   mReport(0).EQUIP_VALUE = mReport(1).EQUIP_VALUE
   mReport(0).SUM_AMOUNT = mReport(1).SUM_AMOUNT
   mReport(0).EQ_IND_ID = mReport(1).EQ_IND_ID
   mReport(0).DEFINE_WORK_YEAR = mReport(1).DEFINE_WORK_YEAR
   mReport(0).REAL_LIFE = mReport(1).REAL_LIFE
   mReport(0).ESTIMATE_VALUE = mReport(1).ESTIMATE_VALUE
   mReport(0).EXPENSE_LAST_YEAR = mReport(1).EXPENSE_LAST_YEAR
   mReport(0).FLAG_CAN_OPERATE = mReport(1).FLAG_CAN_OPERATE
   mReport(0).REASON_DISPOSAL_NAME = mReport(1).REASON_DISPOSAL_NAME
   mReport(0).ORG_CODE_SCODE = mReport(1).ORG_CODE_SCODE
   mReport(0).Org_Name = mReport(1).Org_Name
   mReport(0).EQ_TYPE_NAME = mReport(1).EQ_TYPE_NAME
   mReport(0).EQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
   mReport(0).DISPOSAL_TYPE = mReport(1).DISPOSAL_TYPE
   mReport(0).REPAIR_AMT = mReport(1).REPAIR_AMT
   mReport(0).REPAIR_YEAR = mReport(1).REPAIR_YEAR
   
   mReport(1).No = pData(CONST_NO)
   mReport(1).DOH_NO = pData(CONST_DOH_NO)
   mReport(1).EQ_MAKE_MODEL_NAME = pData(CONST_EQ_MAKE_MODEL_NAME)
   mReport(1).CHASSIS_NUM = pData(CONST_CHASSIS_NUM)
   mReport(1).ENGINE_NUM = pData(CONST_ENGINE_NUM)
   mReport(1).PURCHASE_AMOUNT = pData(CONST_PURCHASE_AMOUNT)
   mReport(1).EQUIP_VALUE = pData(CONST_EQUIP_VALUE)
   mReport(1).SUM_AMOUNT = pData(CONST_SUM_AMOUNT)
   mReport(1).EQ_IND_ID = pData(CONST_EQ_IND_ID)
   mReport(1).DEFINE_WORK_YEAR = pData(CONST_DEFINE_WORK_YEAR)
   mReport(1).REAL_LIFE = pData(CONST_REAL_LIFE)
   mReport(1).ESTIMATE_VALUE = pData(CONST_ESTIMATE_VALUE)
   mReport(1).EXPENSE_LAST_YEAR = pData(CONST_EXPENSE_LAST_YEAR)
   mReport(1).FLAG_CAN_OPERATE = pData(CONST_FLAG_CAN_OPERATE)
   mReport(1).REASON_DISPOSAL_NAME = pData(CONST_REASON_DISPOSAL_NAME)
   mReport(1).ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   mReport(1).Org_Name = pData(CONST_ORG_NAME)
   mReport(1).EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
   mReport(1).EQ_TYPE_CODE = pData(CONST_EQ_TYPE_CODE)
   mReport(1).DISPOSAL_TYPE = pData(CONST_DISPOSAL_TYPE)
   mReport(1).REPAIR_AMT = pData(CONST_REPAIR_AMT)
   mReport(1).REPAIR_YEAR = pData(CONST_REPAIR_YEAR)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeaderReport(ByVal Org_Name As String, ByVal ORG_CODE_SCODE As String)
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String
Dim sCaption3 As String, sCaption4 As String
Dim sHeader As String
Dim StartCurX As Long
Dim StartCurY As Long
Dim CurX As Long
Dim curY As Long

StartCurX = 752
StartCurY = 720

If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ในเงินทุน
   sCaption1 = "บัญชีเครื่องจักรกลที่ควรจำหน่าย / ควรระงับ" & gBudgetEquipType.NonGov_Desc
Else
   sCaption1 = "บัญชีเครื่องจักรกลที่ควรจำหน่าย / ควรระงับ" & gBudgetEquipType.Gov_Desc
End If
sCaption2 = "หน้าที่ " & mVSP.CurrentPage
sCaption3 = Trim$(Org_Name) & " " & Trim$(ORG_CODE_SCODE) & "  ครั้งที่" & mPara("TIMES_NO") & "/" & mPara("BUDGET_YEAR")
sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
With mVSP
'*******************************เก็บค่า*********************
     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder
     CurX = .currentX
     curY = .currentY
'***********************************************************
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
'***************************คืนค่า*****************************
     .FontSize = lngFSize
     .FontBold = blnFBold
     .TableBorder = tblBorder
     .currentX = CurX
     .currentY = curY
'**************************************************************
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
Dim StartCurX As Long
Dim StartCurY As Long

StartCurX = 820
StartCurY = 1908

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   
   .TableBorder = tbNone
   .FontSize = G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
      .TableBorder = tbNone
      sCaption1 = "เงื่อนไข : หน่วยงาน จาก : " & Format_OrgAddress(Replace(Trim$(mPara("ORG_CODE_SCODE_FROM")), "-", "")) & " " & Trim$(mPara("ORG_NAME_FROM"))
      sCaption1 = sCaption1 & " ถึง " & Format_OrgAddress(Replace(Trim$(mPara("ORG_CODE_SCODE_TO")), "-", "")) & " " & Trim$(mPara("ORG_NAME_TO"))
      
      Select Case Trim$(mPara("DISPOSAL_TYPE"))
         Case "1"
            sCaption3 = "เครื่องจักรที่มีอายุใช้งานเกินอายุมาตราฐานที่กำหนดไม่เกิน " & mDefineAge & " เท่า"
         Case "2"
            sCaption3 = "เครื่องจักรที่มีอายุใช้งานเกินอายุมาตราฐานที่กำหนดเกิน " & mDefineAge & " เท่า"
         Case "3"
            sCaption3 = "บัญชีเครื่องจักรที่ระงับจำหน่าย"
         Case Else
            sCaption3 = "ทั้งหมด"
      End Select
      
      sCaption3 = "ประเภทการอนุมัติ : " & sCaption3
      
      .currentX = StartCurX         'กำหนดจุดเริ่มต้นให้กับ printcondition
      .currentY = StartCurY         'กำหนดจุดเริ่มต้นให้กับ printcondition
      
      If Not (Trim$(mPara("ORG_CODE_SCODE_FROM")) = "___-__" And Trim$(mPara("ORG_CODE_SCODE_TO")) = "___-__") Then
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption1 & "|", mCol, , , , , , True)
      End If
      If Not (Trim$(mPara("EQ_TYPE_CODE_FROM")) = "" And Trim$(mPara("EQ_TYPE_CODE_TO")) = "") Then
         If Not (Trim$(mPara("ORG_CODE_SCODE_FROM")) = "___-__" And Trim$(mPara("ORG_CODE_SCODE_TO")) = "___-__") Then
               sCaption2 = "           รหัสประเภทเครื่องจักรกล จาก : " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & " " & Trim$(mPara("EQ_NAME_FROM"))
               sCaption2 = sCaption2 & " ถึง : " & Trim$(mPara("EQ_TYPE_CODE_TO")) & " " & Trim$(mPara("EQ_NAME_TO"))
         Else
               sCaption2 = "เงื่อนไข : รหัสประเภทเครื่องจักรกล จาก : " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & " " & Trim$(mPara("EQ_NAME_FROM"))
               sCaption2 = sCaption2 & " ถึง : " & Trim$(mPara("EQ_TYPE_CODE_TO")) & " " & Trim$(mPara("EQ_NAME_TO"))
         End If
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption2 & "|", mCol, , , , , , True)
      End If
      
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
Dim sHeader As String
Dim lngstartY As Double, lngstartY_2 As Double
Dim lngLineSpacing As Long
Dim aSplit As Variant
Dim i As Long

With mVSP
   
   
    lngFSize = .FontSize
    blnFBold = .FontBold
    tblBorder = .TableBorder
    
   .FontName = G_FONTNAMEHEADER
   .FontSize = 12 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
    lngstartY = .currentY
   
   Dim sCaption2 As String
   Dim sCaption3 As String
   Dim sCaption4 As String
   Dim sCaption5 As String

   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.PageWidth - mVSP.MarginRight, lngstartY
    
   sCaption = "ลำ|หมายเลข|ศูนย์เครื่อง|"
   sCaption2 = "ดับ|เครื่องจักรกล|จักรกล|"
   sCaption3 = "ที่|||"
   sCaption4 = "|||"
   sCaption5 = "|||"
      
   
   sCaption = sCaption & "ยี่ห้อ/รุ่น|ราคาซื้อ|ประเมิน|ดัชนี|อายุ|ใช้งาน|ค่าซ่อม|ครั้งสุดท้าย|สามารถ|ประเมิน|เหตุผล|ผู้มีอำนาจ" & VSP_NEW_LINE
   sCaption2 = sCaption2 & "(MODEL)|หรือได้มา|ค่าซ่อม|สภาพ|มาตร|มาแล้ว|||ปฏิบัติ|มูลค่า|ระงับ|พิจารณา" & VSP_NEW_LINE
   sCaption3 = sCaption3 & "|(บาท)|ตามดัชนี||ฐาน|(ปี)|ปี|(บาท)|งานได้/|ตามสภาพ||" & VSP_NEW_LINE
   sCaption4 = sCaption4 & "||(บาท)||(ปี)||||ไม่ได้|เป็นจริง||" & VSP_NEW_LINE
   
   Call .AddTable(CONST_FORMAT_HEADER_TABLE_EQ_TYPE_1, sHeader, sCaption, mCol, , , , , False, True)
   Call .AddTable(CONST_FORMAT_HEADER_TABLE_EQ_TYPE_1, sHeader, sCaption2, mCol, , , , , False, True)
   .DrawLine .MarginLeft + mCol(8), .currentY, .MarginLeft + mCol(10), .currentY
   lngstartY_2 = .currentY
   Call .AddTable(CONST_FORMAT_HEADER_TABLE_EQ_TYPE_2, sHeader, sCaption3, mCol, , , , , False, True)
   Call .AddTable(CONST_FORMAT_HEADER_TABLE_EQ_TYPE_2, sHeader, sCaption4, mCol, , , , , False, True)
   .DrawLine .MarginLeft + mCol(9), lngstartY_2, .MarginLeft + mCol(9), .currentY
   
   aSplit = Split(CONST_FORMAT_HEADER_TABLE_EQ_TYPE_1, "|")
   For i = 0 To UBound(aSplit) + 1
      If i <> 10 Then
         Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_HEADER_TABLE_EQ_TYPE_1, i + 1, lngstartY, .currentY)
      End If
   Next
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder
   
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
      If Trim$(mReport(0).ORG_CODE_SCODE) = Trim$(mReport(1).ORG_CODE_SCODE) Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If
End If

If Not mCancelPrintHeaderReport Then
   Call PrintHeaderReport(mOrgName, mOrgCode)
   Call PrintHeaderCondition
End If
'
If Not mCancelPrintHeaderTable Then
   Call PrintHeaderTable
End If

'Call PrintFooter

If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
   If mVSP.SaveFile Then
      If Trim$(mReport(0).ORG_CODE_SCODE) = Trim$(mReport(1).ORG_CODE_SCODE) Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooter()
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
      .currentY = mVSP.PageHeight - (mVSP.MarginBottom + 400)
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
   
   
End Sub


