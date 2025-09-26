VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSR817"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR817"
Private Const SCREEN_ID As String = "EMSR817"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private sAPPROVE_DATE As String
Private blnCheckTypeHold As Boolean
Private mOverleyY As Double
Private Const CONST_FORMAT_HEADER_REPORT = "<90|>10" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADERCON_REPORT = "<80|^10|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE = "^5|^10|^15|^8|^8|^10|^10|^8|^8" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = "^5|^10|^15|^8|^8|>10|>10|^8|^8" & VSP_NEW_LINE

Private Type TypeMachine
'-----------
   No As String 'ลำดับ
   EQ_TYPE_CODE  As String  'รหัสประเภทเครื่องหมายเลขเครื่องจักรกล
   ORG_CODE_SCODE As String    'รหัสหน่วยงานEx. 51000   -> VB. 510-00
   DOH_NO As String    'หมายเลขเครื่องจักรกล
   Org_Name As String
   EQ_NAME As String    'ชื่อประเภทเครื่องจักรกล /ชื่อสมรรถนะ
   EQ_TYPE_NAME As String    'ชื่อประเภทเครื่องจักรกล
   EQ_CAP_NAME As String    'ชื่อสมรรถนะ
   EQ_MAKE_MODEL_NAME As String    'ยี่ห้อ/รุ่น
   CHASSIS_NUM As String    'หมายเลขคัชซีส์(ตัวรถ)
   ENGINE_NUM As String    'หมายเลขเครื่องยนต์
   PURCHASE_AMOUNT As String    'ราคาซื้อได้มา
   DEFINE_WORK_YEAR As String    'อายุมาตรฐาน(ปี)
   REAL_LIFE As String    'ใช้งานมาแล้ว(ปี)
   ESTIMATE_VALUE As String    'ประเมินมูลค่าตามสภาพเป็นจริง(บาท)
   LICENSE_NUM As String
   DISPOSAL_TYPE As String
   APPROVE_DATE  As String
   FLAG_APPROVE  As String
End Type

Private mReport() As TypeMachine
Private Const CONST_COL_COUNT = 19
Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_EQ_NAME = 2
Private Const CONST_ORG_CODE_SCODE = 3
Private Const CONST_EQ_MAKE_MODEL_NAME = 4
Private Const CONST_CHASSIS_NUM = 5
Private Const CONST_ENGINE_NUM = 6
Private Const CONST_PURCHASE_AMOUNT = 7
Private Const CONST_DEFINE_WORK_YEAR = 8
Private Const CONST_REAL_LIFE = 9
Private Const CONST_ESTIMATE_VALUE = 10
Private Const CONST_EQ_TYPE_NAME = 11
Private Const CONST_EQ_CAP_NAME = 12
Private Const CONST_ORG_NAME = 13
Private Const CONST_LICENSE_NUM = 14
Private Const CONST_EQ_TYPE_CODE = 15
Private Const CONST_DISPOSAL_TYPE = 16
Private Const CONST_APPROVE_DATE = 17
Private Const CONST_FLAG_APPROVE = 18
'----------
Private lngTextHeight As Long
Private mDefineAge As String
Private Const CONST_MAX_ROW = 25
Private Const gMajorStatus = "Y"
Private lngStartCurrentX As Double
Private lngStartCurrentY As Double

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
   Call gErrhandler.LogError(MODULE_NAME, "SET_FormatPage")
   Err.Raise gErrhandler.LastErrNo, "SET_FormatPage", gErrhandler.LastErrMsg
End Sub

Private Function preview_report(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim mServiceName As String
Dim blnEOF As Boolean
Dim iNoCount As Long
'Dim sData As String
'Dim pData() As String
'Dim i As Long
'Dim mServiceName As String
'Dim blnEOF As Boolean

Dim in_SERVICE_OPTION As String
Dim in_TIMES_NO As String ', in_FLAG_APPROVE As String
Dim in_BUDGET_YEAR As String
Dim in_APPROVE_DATE As String, in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String, in_DISPOSAL_TYPE As String
Dim in_ORG_CODE_SCODE_FROM As String, in_ORG_CODE_SCODE_TO As String

Dim out_ORG_CODE_SCODE As String, out_DOH_NO As String
Dim out_EQ_TYPE_NAME As String, out_EQ_CAP_NAME As String
Dim out_EQ_MAKE_MODEL_NAME As String, out_CHASSIS_NUM As String
Dim out_ENGINE_NUM As String, out_EQ_TYPE_CODE As String
Dim out_PURCHASE_AMOUNT As String
Dim out_LICENSE_NUM As String
Dim out_DEFINE_WORK_YEAR As String
Dim out_REAL_LIFE As String
Dim out_ESTIMATE_VALUE As String
Dim out_ORG_NAME As String
Dim out_DISPOSAL_TYPE As String
Dim out_FLAG_APPROVE As String
Dim out_APPROVE_DATE As String
Dim out_ROW_COUNT As Long
Dim out_COL_COUNT As Long

Dim lng_DOH_NO As Long, lng_EQ_NAME As Long, lng_ORG_CODE_SCODE As Long
Dim lng_EQ_MAKE_MODEL_NAME As Long, lng_CHASSIS_NUM As Long, lng_ENGINE_NUM As Long
Dim lng_PURCHASE_AMOUNT As Long, lng_ORG_NAME As Long
Dim lng_DEFINE_WORK_YEAR As Long, lng_REAL_LIFE As Long
Dim lng_ESTIMATE_VALUE As Long
Dim lng_EQ_TYPE_NAME As Long
Dim lng_EQ_CAP_NAME As Long, lng_LICENSE_NUM As Long
Dim lng_DISPOSAL_TYPE As Long
Dim lng_FLAG_APPROVE As Long
Dim lng_APPROVE_DATE As Long


Dim lng_ROW_COUNT As Long
Dim lng_COL_COUNT As Long

 lng_DOH_NO = 1: lng_EQ_NAME = 1: lng_ORG_CODE_SCODE = 1
 lng_EQ_MAKE_MODEL_NAME = 1: lng_CHASSIS_NUM = 1: lng_ENGINE_NUM = 1
 lng_PURCHASE_AMOUNT = 1: lng_LICENSE_NUM = 1
 lng_DEFINE_WORK_YEAR = 1: lng_REAL_LIFE = 1
 lng_ESTIMATE_VALUE = 1: lng_ORG_NAME = 1
 lng_EQ_TYPE_NAME = 1: lng_DISPOSAL_TYPE = 1
 lng_EQ_CAP_NAME = 1
 lng_ROW_COUNT = 1
 lng_COL_COUNT = 1
 lng_FLAG_APPROVE = 1
 lng_APPROVE_DATE = 1

preview_report = False

in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
in_TIMES_NO = Trim$(mPara("TIMES_NO"))
If mPara("APPROVE_DATE") <> "__/__/____" Then
   sAPPROVE_DATE = DateDMY2YMD(Trim$(mPara("APPROVE_DATE")))
   in_APPROVE_DATE = sAPPROVE_DATE
End If

If (Trim$(mPara("EQ_TYPE_CODE_FROM")) <> "") And (Trim$(mPara("EQ_TYPE_CODE_TO")) <> "") Then
      in_EQ_TYPE_CODE_FROM = Trim$(mPara("EQ_TYPE_CODE_FROM"))
      in_EQ_TYPE_CODE_TO = Trim$(mPara("EQ_TYPE_CODE_TO"))
   End If
   If (Trim$(mPara("ORG_CODE_SCODE_FROM")) <> gConstOrgFormat) And (Trim$(mPara("ORG_CODE_SCODE_TO")) <> gConstOrgFormat) Then
      in_ORG_CODE_SCODE_FROM = Replace(Trim$(mPara("ORG_CODE_SCODE_FROM")), "-", "")
      in_ORG_CODE_SCODE_TO = Replace(Trim$(mPara("ORG_CODE_SCODE_TO")), "-", "")
   End If
   If val(Trim$(mPara("DISPOSAL_TYPE"))) <> 0 Then
      in_DISPOSAL_TYPE = Trim$(mPara("DISPOSAL_TYPE"))
   End If
If Not GetDefineAge Then GoTo BEFORE_EXIT

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "O") Then GoTo BEFORE_EXIT ' นอกเงินทุน
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "TIMES_NO", in_TIMES_NO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "FLAG_APPROVE", gMajorStatus) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "APPROVE_DATE", in_APPROVE_DATE) Then GoTo BEFORE_EXIT
If in_DISPOSAL_TYPE <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_TYPE", in_DISPOSAL_TYPE) Then GoTo BEFORE_EXIT
End If

   If in_EQ_TYPE_CODE_FROM <> "" And in_EQ_TYPE_CODE_TO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   If in_ORG_CODE_SCODE_FROM <> "" And in_ORG_CODE_SCODE_TO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_FROM", in_ORG_CODE_SCODE_FROM) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_TO", in_ORG_CODE_SCODE_TO) Then GoTo BEFORE_EXIT
   End If


mServiceName = "E8_RepEMSR812"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   'GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

out_ROW_COUNT = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
out_COL_COUNT = val(SASDGetValue(gSaSc, rcode, "COL_COUNT"))
out_ORG_CODE_SCODE = SASDGetValue(gSaSc, rcode, "ORG_CODE_SCODE")
out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
out_EQ_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
out_EQ_MAKE_MODEL_NAME = SASDGetValue(gSaSc, rcode, "EQ_MAKE_MODEL_NAME")
out_CHASSIS_NUM = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
out_ENGINE_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_NUM")
out_PURCHASE_AMOUNT = SASDGetValue(gSaSc, rcode, "PURCHASE_AMOUNT")
out_DEFINE_WORK_YEAR = SASDGetValue(gSaSc, rcode, "DEFINE_WORK_YEAR")
out_REAL_LIFE = SASDGetValue(gSaSc, rcode, "REAL_LIFE")
out_ESTIMATE_VALUE = SASDGetValue(gSaSc, rcode, "ESTIMATE_VALUE")
out_LICENSE_NUM = SASDGetValue(gSaSc, rcode, "LICENSE_NUM")
out_DISPOSAL_TYPE = SASDGetValue(gSaSc, rcode, "DISPOSAL_TYPE")
out_FLAG_APPROVE = SASDGetValue(gSaSc, rcode, "FLAG_APPROVE")
out_APPROVE_DATE = SASDGetValue(gSaSc, rcode, "APPROVE_DATE")

'lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
ReDim pData(CONST_COL_COUNT - 1) As String
ReDim mReport(1) As TypeMachine

Call SET_FormatPage
mOrgCode = Format_OrgAddress((GetParam(out_ORG_CODE_SCODE, 1, blnEOF)))
mOrgName = Trim$(GetParam(out_ORG_NAME, 1, blnEOF))
mVSP.newlineSymbol = VSP_NEW_LINE
mVSP.TableSep = VSP_TABLE_SEP
mVSP.StartDoc
If val(out_ROW_COUNT) = 0 Then
'   Call PrintHeaderReport("", "")
End If

mVSP.FontName = G_FONTNAMEDETAIL
mVSP.FontSize = 12 'G_FONTSIZEDETAIL
mVSP.FontBold = G_FONTBOLDDETAIL

For i = 1 To val(out_ROW_COUNT)

'
   pData(CONST_NO) = i
   pData(CONST_DOH_NO) = Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
   pData(CONST_DOH_NO) = IIf(pData(CONST_DOH_NO) <> "", Format_Machine(pData(CONST_DOH_NO), True), pData(CONST_DOH_NO))
   'pData(CONST_EQ_TYPE_NAME) = GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF)
   'pData(CONST_EQ_CAP_NAME) = GetParam(out_EQ_CAP_NAME, lng_EQ_CAP_NAME, blnEOF)
   'pData(CONST_EQ_NAME) = pData(CONST_EQ_TYPE_NAME) & " " & pData(CONST_EQ_CAP_NAME)
   pData(CONST_ORG_CODE_SCODE) = Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF))
   pData(CONST_ORG_CODE_SCODE) = IIf(pData(CONST_ORG_CODE_SCODE) <> "", Format_OrgAddress(pData(CONST_ORG_CODE_SCODE), True), pData(CONST_ORG_CODE_SCODE))
   pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
   pData(CONST_EQ_MAKE_MODEL_NAME) = GetParam(out_EQ_MAKE_MODEL_NAME, lng_EQ_MAKE_MODEL_NAME, blnEOF)
   pData(CONST_CHASSIS_NUM) = GetParam(out_CHASSIS_NUM, lng_CHASSIS_NUM, blnEOF)
   pData(CONST_ENGINE_NUM) = GetParam(out_ENGINE_NUM, lng_ENGINE_NUM, blnEOF)
   pData(CONST_PURCHASE_AMOUNT) = Format_Number(GetParam(out_PURCHASE_AMOUNT, lng_PURCHASE_AMOUNT, blnEOF), 2, True)
   pData(CONST_LICENSE_NUM) = GetParam(out_LICENSE_NUM, lng_LICENSE_NUM, blnEOF)
   pData(CONST_DEFINE_WORK_YEAR) = GetParam(out_DEFINE_WORK_YEAR, lng_DEFINE_WORK_YEAR, blnEOF)
   pData(CONST_REAL_LIFE) = GetParam(out_REAL_LIFE, lng_REAL_LIFE, blnEOF)
   pData(CONST_ESTIMATE_VALUE) = Format_Number(GetParam(out_ESTIMATE_VALUE, lng_ESTIMATE_VALUE, blnEOF), 2, True)
   pData(CONST_EQ_TYPE_NAME) = Trim$(GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF))
   pData(CONST_EQ_TYPE_CODE) = Left$(pData(CONST_DOH_NO), 2)
   pData(CONST_DISPOSAL_TYPE) = Trim$(GetParam(out_DISPOSAL_TYPE, lng_DISPOSAL_TYPE, blnEOF))
   pData(CONST_FLAG_APPROVE) = Trim$(GetParam(out_FLAG_APPROVE, lng_FLAG_APPROVE, blnEOF))
   pData(CONST_APPROVE_DATE) = Trim$(GetParam(out_APPROVE_DATE, lng_APPROVE_DATE, blnEOF))
   pData(CONST_APPROVE_DATE) = ThaiDate(Trim$(pData(CONST_APPROVE_DATE)), True)
      
   If Trim$(pData(CONST_FLAG_APPROVE)) = FLAG_N Then   'ไม่อนุมัติก็ให้ไปอยู่ใน type 3
    pData(CONST_DISPOSAL_TYPE) = "3"
   End If


   If val(Trim$(mPara("DISPOSAL_TYPE"))) = val(DISPOSAL_TYPE_NO_EXCEED) Or val(Trim$(mPara("DISPOSAL_TYPE"))) = val(DISPOSAL_TYPE_EXCEED) Or _
      val(Trim$(mPara("DISPOSAL_TYPE"))) = val(DISPOSAL_TYPE_HOLD) Then
   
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
      
    Else  ' เฉพาะ case ที่เลือกทั้งหมด
    
         If Trim$(pData(CONST_ORG_CODE_SCODE)) <> Trim$(mReport(1).ORG_CODE_SCODE) Then
         
            iNoCount = 0
            If val(Trim$(pData(CONST_DISPOSAL_TYPE))) = val(DISPOSAL_TYPE_HOLD) Then
                blnCheckTypeHold = True
            Else
                blnCheckTypeHold = False
            End If
         Else
         
            If val(Trim$(pData(CONST_DISPOSAL_TYPE))) = val(DISPOSAL_TYPE_HOLD) Then
               If Not blnCheckTypeHold Then
                blnCheckTypeHold = True
                iNoCount = 0
               End If
            End If
            If Trim$(pData(CONST_DISPOSAL_TYPE)) <> Trim$(mReport(1).DISPOSAL_TYPE) Then
               If Not blnCheckTypeHold Then
                  iNoCount = 0
               End If
            Else
               If Trim$(pData(CONST_EQ_TYPE_CODE)) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
                  iNoCount = 0
               End If
            End If
            
         End If
         

         
    End If
   
   iNoCount = iNoCount + 1
   pData(CONST_NO) = iNoCount
  
   Call GetData(pData)
   Call PrintDetail(i)
Next
'Call PrintFooter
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
Dim sCaption As String
Dim sDetail As String
Dim sHeader As String
Dim StartY As Long
Dim lngMaxRow As Long
Dim sDisposal As String

If mVSP.currentY > (mVSP.PageHeight - (mVSP.MarginBottom + 1200)) Then
      mVSP.NewPage
   Else
      If Index <> 1 Then
      If mReport(1).ORG_CODE_SCODE <> mReport(0).ORG_CODE_SCODE Then
            mOrgName = mReport(1).Org_Name
            mOrgCode = mReport(1).ORG_CODE_SCODE
            Call mVSP.NewPage
      Else
            mOrgName = mReport(0).Org_Name
            mOrgCode = mReport(0).ORG_CODE_SCODE
         End If
      End If
   End If

sDetail = mReport(1).No & "|"

sDetail = sDetail & mReport(1).DOH_NO & "|" & mReport(1).EQ_MAKE_MODEL_NAME & "|"
sDetail = sDetail & mReport(1).DEFINE_WORK_YEAR & "|" & mReport(1).REAL_LIFE & "|"
sDetail = sDetail & Format_Number(mReport(1).PURCHASE_AMOUNT, 2, True) & "|"
sDetail = sDetail & Format_Number(mReport(1).ESTIMATE_VALUE, 2, True) & "|"
sDetail = sDetail & mReport(1).LICENSE_NUM & "|" & mReport(1).APPROVE_DATE & VSP_NEW_LINE
sCaption = mReport(1).EQ_TYPE_CODE & "  " & mReport(1).EQ_TYPE_NAME

   With mVSP
   Select Case Trim$(mPara("DISPOSAL_TYPE"))
      Case "1"
         If mReport(1).DISPOSAL_TYPE = "1" Then
            If mReport(1).EQ_TYPE_CODE <> mReport(0).EQ_TYPE_CODE Then
               Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol)
               Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
            Else
               If mReport(1).ORG_CODE_SCODE <> mReport(0).ORG_CODE_SCODE Then
                  Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol)
                  Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
               Else
                  Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
               End If
            End If
         End If
      Case "2"
         If mReport(1).DISPOSAL_TYPE = "2" Then
            If mReport(1).EQ_TYPE_CODE <> mReport(0).EQ_TYPE_CODE Then
               Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol)
               Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
            Else
               If mReport(1).ORG_CODE_SCODE <> mReport(0).ORG_CODE_SCODE Then
                  Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol)
                  Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
               Else
                  Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
               End If
            End If
         End If
      Case "3"
         If mReport(1).DISPOSAL_TYPE = "3" Then
            If mReport(1).EQ_TYPE_CODE <> mReport(0).EQ_TYPE_CODE Then
               Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol)
               Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
            Else
               If mReport(1).ORG_CODE_SCODE <> mReport(0).ORG_CODE_SCODE Then
                  Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol)
                  Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
               Else
                  Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
               End If
            End If
         End If
      
      Case Else
         If mReport(1).DISPOSAL_TYPE <> mReport(0).DISPOSAL_TYPE Then
            If blnCheckTypeHold Then  '  กรณืที่เป็นระงับ  และไม่อนุมัติ
               If val(Trim$(mReport(1).DISPOSAL_TYPE)) = 3 Then
                  sDisposal = "เครื่องจักรที่ควรระงับ"
                  .FontSize = 13
                  Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sDisposal & "|", mCol)
                  .FontSize = 13
                  sCaption = mReport(1).EQ_TYPE_CODE & "  " & mReport(1).EQ_TYPE_NAME
                  Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol)
                  Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
                  
               Else
               
                  .FontSize = 13
                  If mReport(1).EQ_TYPE_CODE <> mReport(0).EQ_TYPE_CODE Then
                     sCaption = mReport(1).EQ_TYPE_CODE & "  " & mReport(1).EQ_TYPE_NAME
                     Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol)
                  End If
                  Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
               End If
               
            Else
               Select Case Trim$(mReport(1).DISPOSAL_TYPE)
                  Case "1"
                     sDisposal = "เครื่องจักรกลที่ควรจำหน่ายและที่มีอายุการใช้งานเกินอายุมาตราฐานที่กำหนดไม่เกิน " & mDefineAge & " เท่า"
                  Case "2"
                     sDisposal = "เครื่องจักรกลที่ควรจำหน่ายและที่มีอายุการใช้งานเกินอายุมาตราฐานที่กำหนดเกิน " & mDefineAge & " เท่า"
                  Case "3"
                     sDisposal = "เครื่องจักรที่ควรระงับ"
               End Select
               .FontSize = 13
               Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sDisposal & "|", mCol)
               .FontSize = 13
               sCaption = mReport(1).EQ_TYPE_CODE & "  " & mReport(1).EQ_TYPE_NAME
               Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol)
               Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
            End If
         ElseIf mReport(1).ORG_CODE_SCODE <> mReport(0).ORG_CODE_SCODE Then
            Select Case Trim$(mReport(1).DISPOSAL_TYPE)
               Case "1"
                  sDisposal = "เครื่องจักรกลที่ควรจำหน่ายและที่มีอายุการใช้งานไม่เกิน " & mDefineAge & " เท่าของอายุใช้งานมาตรฐาน"
               Case "2"
                  sDisposal = "เครื่องจักรกลที่ควรจำหน่ายและที่มีอายุการใช้งานเกิน " & mDefineAge & " เท่าของอายุใช้งานมาตรฐาน"
               Case "3"
                  sDisposal = "เครื่องจักรที่ควรระงับ"
                  blnCheckTypeHold = True
            End Select
            .FontSize = 13
            Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sDisposal & "|", mCol, , , , , , True)
            .FontSize = 13
            sCaption = mReport(1).EQ_TYPE_CODE & " " & mReport(1).EQ_TYPE_NAME
            Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol, , , , , , True)
            Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol, , , , , , True)
         Else
            If mReport(1).EQ_TYPE_CODE <> mReport(0).EQ_TYPE_CODE Then
               sCaption = mReport(1).EQ_TYPE_CODE & " " & mReport(1).EQ_TYPE_NAME
               Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption & "|", mCol)
               Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
            Else
               Call .AddTable(CONST_FORMAT_DETAIL_TABLE, "", sDetail, mCol)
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
If Not SASDAddVar(gSaSc, pSASD, "FLAG_APPROVE", gMajorStatus) Then GoTo BEFORE_EXIT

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
   mReport(0).EQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
   mReport(0).DOH_NO = mReport(1).DOH_NO
   mReport(0).EQ_NAME = mReport(1).EQ_NAME
   mReport(0).ORG_CODE_SCODE = mReport(1).ORG_CODE_SCODE
   mReport(0).Org_Name = mReport(1).Org_Name
   mReport(0).EQ_MAKE_MODEL_NAME = mReport(1).EQ_MAKE_MODEL_NAME
   mReport(0).CHASSIS_NUM = mReport(1).CHASSIS_NUM
   mReport(0).ENGINE_NUM = mReport(1).ENGINE_NUM
   mReport(0).PURCHASE_AMOUNT = mReport(1).PURCHASE_AMOUNT
   mReport(0).DEFINE_WORK_YEAR = mReport(1).DEFINE_WORK_YEAR
   mReport(0).REAL_LIFE = mReport(1).REAL_LIFE
   mReport(0).ESTIMATE_VALUE = mReport(1).ESTIMATE_VALUE
   mReport(0).EQ_TYPE_NAME = mReport(1).EQ_TYPE_NAME
   mReport(0).EQ_CAP_NAME = mReport(1).EQ_CAP_NAME
   mReport(0).LICENSE_NUM = mReport(1).LICENSE_NUM
   mReport(0).EQ_TYPE_CODE = mReport(1).EQ_TYPE_CODE
   mReport(0).DISPOSAL_TYPE = mReport(1).DISPOSAL_TYPE
   mReport(0).FLAG_APPROVE = mReport(1).FLAG_APPROVE
   mReport(0).APPROVE_DATE = mReport(1).APPROVE_DATE
   
   mReport(1).No = pData(CONST_NO)
   mReport(1).EQ_TYPE_CODE = Mid$(pData(CONST_DOH_NO), 1, 2)
   mReport(1).DOH_NO = pData(CONST_DOH_NO)
   mReport(1).EQ_NAME = pData(CONST_EQ_NAME)
   mReport(1).ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   mReport(1).Org_Name = pData(CONST_ORG_NAME)
   mReport(1).EQ_MAKE_MODEL_NAME = pData(CONST_EQ_MAKE_MODEL_NAME)
   mReport(1).CHASSIS_NUM = pData(CONST_CHASSIS_NUM)
   mReport(1).ENGINE_NUM = pData(CONST_ENGINE_NUM)
   mReport(1).PURCHASE_AMOUNT = pData(CONST_PURCHASE_AMOUNT)
   mReport(1).DEFINE_WORK_YEAR = pData(CONST_DEFINE_WORK_YEAR)
   mReport(1).REAL_LIFE = pData(CONST_REAL_LIFE)
   mReport(1).ESTIMATE_VALUE = pData(CONST_ESTIMATE_VALUE)
   mReport(1).EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
   mReport(1).EQ_CAP_NAME = pData(CONST_EQ_CAP_NAME)
   mReport(1).LICENSE_NUM = pData(CONST_LICENSE_NUM)
   mReport(1).EQ_TYPE_CODE = pData(CONST_EQ_TYPE_CODE)
   mReport(1).DISPOSAL_TYPE = pData(CONST_DISPOSAL_TYPE)
   mReport(1).FLAG_APPROVE = pData(CONST_FLAG_APPROVE)
   mReport(1).APPROVE_DATE = pData(CONST_APPROVE_DATE)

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
Dim sCaption5 As String
Dim sHeader As String
Dim StartCurX As Long
Dim StartCurY As Long
Dim CurX As Long
Dim curY As Long

StartCurX = 752
StartCurY = 720


If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ในเงินทุน
   sCaption1 = "เครื่องจักร " & gBudgetEquipType.NonGov_Desc & "ค่าเครื่องจักรกลของกรมทางหลวง"
Else
   sCaption1 = "เครื่องจักร " & gBudgetEquipType.Gov_Desc & "ค่าเครื่องจักรกลของกรมทางหลวง"
End If
sCaption2 = "หน้าที่ " & mVSP.CurrentPage
sCaption3 = "รายละเอียดเครื่องจักรกลที่ อนุมัติ / ระงับ จำหน่าย " '& mDefineAge & " เท่า "
sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
sCaption5 = Org_Name & " " & ORG_CODE_SCODE & " ครั้งที่ " & mPara("TIMES_NO") & "/" & mPara("BUDGET_YEAR")
If Trim$(sAPPROVE_DATE) <> "" Then
  sCaption5 = sCaption5 & " วันที่อนุมัติ " & ThaiShortDate(sAPPROVE_DATE)
End If
With mVSP
      
    '*******************************เก็บค่า*********************
     lngFSize = .FontSize
     blnFBold = .FontBold

'***********************************************************
      mOverleyY = .currentY
      Call PrintHeaderGlobal(mVSP, sCaption1, sCaption3 & vbCrLf & sCaption5, GetServerUserDate(True), , , , "<28|^44|>28" & VSP_NEW_LINE)
    CurX = .currentX
     curY = .currentY - 575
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
'      '=================  New Line ==================
'     .FontSize = G_FONTSIZETOP  ' 16
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption5 & vbCrLf
'
'      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "|", mCol)
'     .FontSize = G_FONTSIZETOP  ' 16
'     .FontBold = True
'      Call .AddTable("^20|^60|^20;", sHeader, "|" & sCaption5 & "|;", mCol)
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
Dim sFlag As Boolean
Dim StartCurX As Long
Dim StartCurY As Long

StartCurX = 752
StartCurY = 1900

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
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption1 & "|", mCol)
      End If
      If Not (Trim$(mPara("EQ_TYPE_CODE_FROM")) = "" And Trim$(mPara("EQ_TYPE_CODE_TO")) = "") Then
         If Not (Trim$(mPara("ORG_CODE_SCODE_FROM")) = "___-__" And Trim$(mPara("ORG_CODE_SCODE_TO")) = "___-__") Then
               sCaption2 = "           รหัสประเภทเครื่องจักรกล จาก : " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & " " & Trim$(mPara("EQ_NAME_FROM"))
               sCaption2 = sCaption2 & " ถึง : " & Trim$(mPara("EQ_TYPE_CODE_TO")) & " " & Trim$(mPara("EQ_NAME_TO"))
         Else
               sCaption2 = "เงื่อนไข : รหัสประเภทเครื่องจักรกล จาก : " & Trim$(mPara("EQ_TYPE_CODE_FROM")) & " " & Trim$(mPara("EQ_NAME_FROM"))
               sCaption2 = sCaption2 & " ถึง : " & Trim$(mPara("EQ_TYPE_CODE_TO")) & " " & Trim$(mPara("EQ_NAME_TO"))
         End If
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption2 & "|", mCol)
      End If
      
      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, sCaption3 & "|", mCol)
   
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
''Dim blnFBold As Boolean
''Dim lngFSize As Long
''Dim tblBorder As TableBorderSettings
''Dim sCaption As String
''Dim sHeader As String
''Dim lngstartY As Long
''Dim lngLineSpacing As Long

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption As String
Dim i As Long
   sCaption = "ลำดับที่|หมายเลข เครื่องจักรกล|"
   sCaption = sCaption & "ยี่ห้อ-รุ่น|"
   sCaption = sCaption & "อายุใช้งาน มาตรฐาน  (ปี)|ใช้งาน มาแล้ว (ปี)|"
   sCaption = sCaption & "ราคาซื้อ หรือได้มา (บาท)|ประเมินค่า ตามสภาพ เป็นจริง(บาท)|"
   sCaption = sCaption & "หมายเลข ทะเบียน|วันที่อนุมัติ" & VSP_NEW_LINE
   
  

With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   .FontBold = False
   .FontSize = 13
   .TableBorder = tbAll

   .StartTable
   Call .AddTable(CONST_FORMAT_TABLE, "", sCaption, mCol)
   Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 1, 10)
   .EndTable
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

