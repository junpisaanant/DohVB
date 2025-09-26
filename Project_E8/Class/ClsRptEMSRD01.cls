VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSRD01"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSRD01"
Private Const SCREEN_ID As String = "EMSRD01"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private sAPPROVE_DATE As String

Private mOverleyY As Double

Private Const CONST_FORMAT_HEADER_REPORT = "<60|^20|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADERCON_REPORT = "<98|^1|^1" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER1_TABLE = "^3|^16|^6|^20|^5|^12|^7|^7|^7|^7|^7" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER2_TABLE = "^3|^4|^12|<6|^5|^8|^9|^5|^5|^7|^7|^7|^7|^7|^7" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = "^3|^4|<12|<6|<5|<8|<9|>5|>5|>7|>7|>7|^7|^7|>7" & VSP_NEW_LINE

Private Type TypeMachine
'-----------
   No As String 'ลำดับ
   ORG_CODE_SCODE As String    'รหัสหน่วยงานEx. 51000   -> VB. 510-00
   JN5_DOC_NO As String
   Org_Name As String
   OFF_EQ_MAKE_NAME As String
   ASSET_OFF_EQ_NAME As String
   OFF_EQ_NO As String
   Quantity As String
   UNIT_PRICE As String
   TOTAL_PRICE As String
   CURRENT_PRICE As String
   LAST_SALES_PRICE As String
   FLAG_DISPOSAL_NAME As String
   FLAG_DISPOSAL As String
   FLAG_APPROVE As String
   FLAG_APPROVE_NAME As String
   PRICE_SALES As String
End Type

Private mReport() As TypeMachine
Private Const CONST_COL_COUNT = 17
Private Const CONST_NO = 0
Private Const CONST_ORG_CODE_SCODE = 1
Private Const CONST_JN5_DOC_NO = 2
Private Const CONST_ORG_NAME = 3
Private Const CONST_OFF_EQ_MAKE_NAME = 4
Private Const CONST_ASSET_NAME = 5
Private Const CONST_ITEM_NO = 6
Private Const CONST_QUANTITY = 7
Private Const CONST_UNIT_PRICE = 8
Private Const CONST_TOTAL_PRICE = 9
Private Const CONST_CURRENT_PRICE = 10
Private Const CONST_LAST_SALES_PRICE = 11
Private Const CONST_FLAG_DISPOSAL_NAME = 12
Private Const CONST_FLAG_DISPOSAL = 13
Private Const CONST_FLAG_APPROVE = 14
Private Const CONST_FLAG_APPROVE_NAME = 15
Private Const CONST_PRICE_SALES = 16
'----------
Private lngTextHeight As Long
Private mDefineAge As String
Private Const CONST_MAX_ROW = 25
Private Const gMajorStatus = "Y"
Private lngStartCurrentX As Double
Private lngStartCurrentY As Double
Private mblLastPage As Boolean

Private mStartY As Double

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

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean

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
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .TableBorder = tbNone
   
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP


End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_FormatPage")
   Err.Raise gErrhandler.LastErrNo, "SET_FormatPage", gErrhandler.LastErrMsg
End Sub

Private Function preview_report2(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowcount As Long, iNoCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sOrgCode As String
Dim sOrgSCode As String
Dim cls As clsPipeData

Dim iNo As Long, iNn As Long
Dim New_ORG_CODE_SCODE As String
Dim new_org_name As String

Dim in_BUDGET_YEAR As String
Dim in_ORG_CODE_FR As String
Dim in_ORG_CODE_TO As String


Dim mServiceName As String

preview_report2 = False
in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
in_ORG_CODE_FR = Format_OrgAddress(Trim$(mPara("ORG_CODE_FR")), False)
in_ORG_CODE_TO = Format_OrgAddress(Trim$(mPara("ORG_CODE_TO")), False)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", in_ORG_CODE_FR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", in_ORG_CODE_TO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "PRODUCT_TYPE", mPara("PRODUCT_TYPE")) Then GoTo BEFORE_EXIT

mServiceName = "E13_RepEMSRD01"

If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
lngRowcount = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, lngRowcount, CONST_COL_COUNT - 1, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
      Call cls.SetValue(1, "ORG_CODE")
      Call cls.SetValue(2, "ORG_SUBCODE")
      Call cls.SetValue(3, "JN5_DOC_NO")
      Call cls.SetValue(4, "ORG_NAME")
      Call cls.SetValue(5, "OFF_EQ_MAKE_NAME")
      Call cls.SetValue(6, "ASSET_NAME")
      Call cls.SetValue(7, "ITEM_NO")
      Call cls.SetValue(8, "QUANTITY")
      Call cls.SetValue(9, "UNIT_PRICE")
      Call cls.SetValue(10, "TOTAL_PRICE")
      Call cls.SetValue(11, "CURRENT_PRICE")
      Call cls.SetValue(12, "LAST_SALES_PRICE")
      Call cls.SetValue(13, "FLAG_DISPOSAL")
      Call cls.SetValue(14, "FLAG_APPROVE")
      Call cls.SetValue(15, "PRICE_SALES")
      
      
ReDim pData(CONST_COL_COUNT - 1) As String
ReDim mReport(1) As TypeMachine

iNo = 1
Call SET_FormatPage
mVSP.StartDoc
mVSP.FontName = G_FONTNAMEDETAIL
mVSP.FontSize = 10 'G_FONTSIZEDETAIL
mVSP.FontBold = G_FONTBOLDDETAIL
      
   For i = 1 To lngRowcount

   sOrgCode = ""
   sOrgSCode = ""
   pData(CONST_NO) = str(iNo)
   sOrgCode = Trim$(cls.GetValue(1))
   sOrgSCode = Trim$(cls.GetValue(2))
   pData(CONST_ORG_CODE_SCODE) = sOrgCode & sOrgSCode
   pData(CONST_ORG_CODE_SCODE) = IIf(pData(CONST_ORG_CODE_SCODE) <> "", Format_OrgAddress(pData(CONST_ORG_CODE_SCODE), True), pData(CONST_ORG_CODE_SCODE))
   pData(CONST_JN5_DOC_NO) = cls.GetValue(3)
   pData(CONST_ORG_NAME) = cls.GetValue(4)
   pData(CONST_OFF_EQ_MAKE_NAME) = cls.GetValue(5)
   pData(CONST_ASSET_NAME) = cls.GetValue(6)
   pData(CONST_ITEM_NO) = cls.GetValue(7)
   pData(CONST_QUANTITY) = cls.GetValue(8)
   pData(CONST_UNIT_PRICE) = cls.GetValue(9)
   pData(CONST_TOTAL_PRICE) = Format_Number(cls.GetValue(10))
   pData(CONST_CURRENT_PRICE) = Format_Number(cls.GetValue(11))
   pData(CONST_LAST_SALES_PRICE) = Format_Number(cls.GetValue(12))
   pData(CONST_FLAG_DISPOSAL) = cls.GetValue(13)
   If Trim$(pData(CONST_FLAG_DISPOSAL)) = "Y" Then
      pData(CONST_FLAG_DISPOSAL_NAME) = "ควรจำหน่าย"
   ElseIf Trim$(pData(CONST_FLAG_DISPOSAL)) = "N" Then
      pData(CONST_FLAG_DISPOSAL_NAME) = "ควรระงับ"
   Else
      pData(CONST_FLAG_DISPOSAL_NAME) = ""
   End If
   
   pData(CONST_FLAG_APPROVE) = cls.GetValue(14)
   If Trim$(pData(CONST_FLAG_APPROVE)) = "Y" Then
      pData(CONST_FLAG_APPROVE_NAME) = "อนุมัติ"
   ElseIf Trim$(pData(CONST_FLAG_APPROVE)) = "N" Then
      pData(CONST_FLAG_APPROVE_NAME) = "ไม่อนุมัติ"
   Else
      pData(CONST_FLAG_APPROVE_NAME) = ""
   End If
  pData(CONST_PRICE_SALES) = Format_Number(cls.GetValue(15))
 '---------
 '---------
New_ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
new_org_name = pData(CONST_ORG_NAME)
         'If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
      If Trim$(pData(CONST_ORG_CODE_SCODE)) = Trim$(mReport(1).ORG_CODE_SCODE) Then
         iNn = iNo
         pData(CONST_NO) = ""
         iNo = iNn
         
         pData(CONST_ORG_CODE_SCODE) = ""
         pData(CONST_ORG_NAME) = ""
         'iNoCount = 0
         ElseIf Trim$(pData(CONST_ORG_CODE_SCODE)) <> Trim$(mReport(1).ORG_CODE_SCODE) Then
         iNo = iNo + 1
      End If

   Call GetData(pData)
   Call PrintDetail(i)
   mReport(1).ORG_CODE_SCODE = New_ORG_CODE_SCODE
   mReport(1).Org_Name = new_org_name
Next


mblLastPage = True
'Call PrintFooter
mVSP.EndDoc
Call PrintOverlayPageNo(mVSP, , mOverleyY)

preview_report2 = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "preview_report2")
   Err.Raise gErrhandler.LastErrNo, "preview_report2", gErrhandler.LastErrMsg
End Function

Private Function preview_report(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowcount As Long, iNoCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sOrgCode As String
Dim sOrgSCode As String

Dim iNo As Long, iNn As Long
Dim New_ORG_CODE_SCODE As String
Dim new_org_name As String

Dim in_BUDGET_YEAR As String
Dim in_ORG_CODE_FR As String
Dim in_ORG_CODE_TO As String

Dim out_ORG_CODE As String
Dim out_ORG_SUBCODE As String, out_JN5_DOC_NO As String
Dim out_ORG_NAME As String, out_UNIT_PRICE As String
Dim out_QUANTITY As String
Dim out_OFF_EQ_MAKE_NAME As String
Dim out_ASSET_NAME As String
Dim out_ITEM_NO As String
Dim out_TOTAL_PRICE As String
Dim out_CURRENT_PRICE As String
Dim out_LAST_SALES_PRICE As String
Dim out_FLAG_DISPOSAL As String
Dim out_FLAG_APPROVE As String
Dim out_PRICE_SALES As String

Dim lng_ORG_CODE As Long, lng_ORG_SUBCODE As Long, lng_ORG_NAME As Long, lng_JN5_DOC_NO As Long
Dim lng_OFF_EQ_MAKE_NAME As Long
Dim lng_ASSET_NAME As Long
Dim lng_ITEM_NO As Long
Dim lng_QUANTITY As Long
Dim lng_UNIT_PRICE As Long, lng_TOTAL_PRICE As Long
Dim lng_CURRENT_PRICE As Long, lng_LAST_SALES_PRICE As Long
Dim lng_FLAG_DISPOSAL As Long
Dim lng_FLAG_APPROVE As Long, lng_PRICE_SALES As Long


Dim mServiceName As String
Dim blnEOF As Boolean

preview_report = False
in_BUDGET_YEAR = Trim$(mPara("BUDGET_YEAR"))
in_ORG_CODE_FR = Format_OrgAddress(Trim$(mPara("ORG_CODE_FR")), False)
in_ORG_CODE_TO = Format_OrgAddress(Trim$(mPara("ORG_CODE_TO")), False)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", in_ORG_CODE_FR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", in_ORG_CODE_TO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "PRODUCT_TYPE", mPara("PRODUCT_TYPE")) Then GoTo BEFORE_EXIT

mServiceName = "E13_RepEMSRD01"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

out_ORG_CODE = SASDGetValue(gSaSc, rcode, "ORG_CODE")
out_ORG_SUBCODE = SASDGetValue(gSaSc, rcode, "ORG_SUBCODE")
out_JN5_DOC_NO = SASDGetValue(gSaSc, rcode, "JN5_DOC_NO")
out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
out_OFF_EQ_MAKE_NAME = SASDGetValue(gSaSc, rcode, "OFF_EQ_MAKE_NAME")
out_ASSET_NAME = SASDGetValue(gSaSc, rcode, "ASSET_NAME")
out_ITEM_NO = SASDGetValue(gSaSc, rcode, "ITEM_NO")
out_QUANTITY = SASDGetValue(gSaSc, rcode, "QUANTITY")
out_UNIT_PRICE = SASDGetValue(gSaSc, rcode, "UNIT_PRICE")
out_TOTAL_PRICE = SASDGetValue(gSaSc, rcode, "TOTAL_PRICE")
out_CURRENT_PRICE = SASDGetValue(gSaSc, rcode, "CURRENT_PRICE")
out_LAST_SALES_PRICE = SASDGetValue(gSaSc, rcode, "LAST_SALES_PRICE")
out_FLAG_DISPOSAL = SASDGetValue(gSaSc, rcode, "FLAG_DISPOSAL")
out_FLAG_APPROVE = SASDGetValue(gSaSc, rcode, "FLAG_APPROVE")
out_PRICE_SALES = SASDGetValue(gSaSc, rcode, "PRICE_SALES")

lngRowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
ReDim pData(CONST_COL_COUNT - 1) As String
ReDim mReport(1) As TypeMachine

 lng_ORG_CODE = 1: lng_ORG_SUBCODE = 1: lng_ORG_NAME = 1
 lng_JN5_DOC_NO = 1: lng_OFF_EQ_MAKE_NAME = 1: lng_ITEM_NO = 1
 lng_ASSET_NAME = 1: lng_QUANTITY = 1: lng_UNIT_PRICE = 1
 lng_TOTAL_PRICE = 1: lng_CURRENT_PRICE = 1
 lng_LAST_SALES_PRICE = 1
 lng_FLAG_DISPOSAL = 1
 lng_FLAG_APPROVE = 1: lng_PRICE_SALES = 1

iNo = 1
Call SET_FormatPage
mVSP.StartDoc
mVSP.FontName = G_FONTNAMEDETAIL
mVSP.FontSize = 10 'G_FONTSIZEDETAIL
mVSP.FontBold = G_FONTBOLDDETAIL

For i = 1 To lngRowcount

   sOrgCode = ""
   sOrgSCode = ""
   
   pData(CONST_NO) = str(iNo)
   sOrgCode = Trim$(GetParam(out_ORG_CODE, lng_ORG_CODE, blnEOF))
   sOrgSCode = Trim$(GetParam(out_ORG_SUBCODE, lng_ORG_SUBCODE, blnEOF))
   pData(CONST_ORG_CODE_SCODE) = sOrgCode & sOrgSCode
   pData(CONST_ORG_CODE_SCODE) = IIf(pData(CONST_ORG_CODE_SCODE) <> "", Format_OrgAddress(pData(CONST_ORG_CODE_SCODE), True), pData(CONST_ORG_CODE_SCODE))
   pData(CONST_JN5_DOC_NO) = Trim$(GetParam(out_JN5_DOC_NO, lng_JN5_DOC_NO, blnEOF))
   pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
   pData(CONST_OFF_EQ_MAKE_NAME) = GetParam(out_OFF_EQ_MAKE_NAME, lng_OFF_EQ_MAKE_NAME, blnEOF)
   pData(CONST_ASSET_NAME) = GetParam(out_ASSET_NAME, lng_ASSET_NAME, blnEOF)
   pData(CONST_ITEM_NO) = GetParam(out_ITEM_NO, lng_ITEM_NO, blnEOF)
   pData(CONST_QUANTITY) = GetParam(out_QUANTITY, lng_QUANTITY, blnEOF)
   pData(CONST_UNIT_PRICE) = GetParam(out_UNIT_PRICE, lng_UNIT_PRICE, blnEOF)
   pData(CONST_TOTAL_PRICE) = Format_Number(GetParam(out_TOTAL_PRICE, lng_TOTAL_PRICE, blnEOF))
   pData(CONST_CURRENT_PRICE) = Format_Number(GetParam(out_CURRENT_PRICE, lng_CURRENT_PRICE, blnEOF))
   pData(CONST_LAST_SALES_PRICE) = Format_Number(GetParam(out_LAST_SALES_PRICE, lng_LAST_SALES_PRICE, blnEOF), 2, True)
   pData(CONST_FLAG_DISPOSAL) = GetParam(out_FLAG_DISPOSAL, lng_FLAG_DISPOSAL, blnEOF)
   If Trim$(pData(CONST_FLAG_DISPOSAL)) = "Y" Then
      pData(CONST_FLAG_DISPOSAL_NAME) = "ควรจำหน่าย"
   ElseIf Trim$(pData(CONST_FLAG_DISPOSAL)) = "N" Then
      pData(CONST_FLAG_DISPOSAL_NAME) = "ควรระงับ"
   Else
      pData(CONST_FLAG_DISPOSAL_NAME) = ""
   End If
   
   pData(CONST_FLAG_APPROVE) = GetParam(out_FLAG_APPROVE, lng_FLAG_APPROVE, blnEOF)
   If Trim$(pData(CONST_FLAG_APPROVE)) = "Y" Then
      pData(CONST_FLAG_APPROVE_NAME) = "อนุมัติ"
   ElseIf Trim$(pData(CONST_FLAG_APPROVE)) = "N" Then
      pData(CONST_FLAG_APPROVE_NAME) = "ไม่อนุมัติ"
   Else
      pData(CONST_FLAG_APPROVE_NAME) = ""
   End If
  pData(CONST_PRICE_SALES) = Format_Number(GetParam(out_PRICE_SALES, lng_PRICE_SALES, blnEOF), 2, True)
 '---------
 '---------
New_ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
new_org_name = pData(CONST_ORG_NAME)
         'If Trim$(mPara("TYPE")) = "TYPE_ORG" Then 'หน่วยงาน
      If Trim$(pData(CONST_ORG_CODE_SCODE)) = Trim$(mReport(1).ORG_CODE_SCODE) Then
         iNn = iNo
         pData(CONST_NO) = ""
         iNo = iNn
         
         pData(CONST_ORG_CODE_SCODE) = ""
         pData(CONST_ORG_NAME) = ""
         'iNoCount = 0
         ElseIf Trim$(pData(CONST_ORG_CODE_SCODE)) <> Trim$(mReport(1).ORG_CODE_SCODE) Then
         iNo = iNo + 1
      End If

  
   Call GetData(pData)
   Call PrintDetail(i)
   mReport(1).ORG_CODE_SCODE = New_ORG_CODE_SCODE
   mReport(1).Org_Name = new_org_name
Next
mblLastPage = True
'Call PrintFooter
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
Dim tblBorder As TableBorderSettings

lngMaxRow = val(mVSP.CurrentPage) * val(CONST_MAX_ROW)

''If mReport(1).Org_Task = "C" Then
''   Call mVSP.NewPage
''End If

If Index > lngMaxRow Then   'check ว่า จำนวน record มากกว่าในแต่ละหน้าหรือยัง
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.NewPage
End If

tblBorder = mVSP.TableBorder
mVSP.TableBorder = tbColumns
If Index = 1 Then  '  แถวแรก
   mStartY = mVSP.currentY
   'Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption & "||;", mCol, , , , , , True)
   'lngTextHeight = mVSP.currentY - StartY   ' เก็บความสูงของ text
'Else
'
'   If Trim$(mReport(0).EQ_TYPE_CODE) <> Trim$(mReport(1).EQ_TYPE_CODE) Then
'
'      Call mVSP.AddTable(CONST_FORMAT_GROUP_TABLE, sHeader, sCaption, mCol, , , , , , True)
   
   
End If
mStartY = mVSP.currentY


sDetail = mReport(1).No & "|"
sDetail = sDetail & mReport(1).ORG_CODE_SCODE & "|" & mReport(1).Org_Name & "|"
sDetail = sDetail & mReport(1).JN5_DOC_NO & "|" & mReport(1).OFF_EQ_MAKE_NAME & "|"
sDetail = sDetail & mReport(1).ASSET_OFF_EQ_NAME & "|" & mReport(1).OFF_EQ_NO & "|"
sDetail = sDetail & mReport(1).Quantity & "|" & mReport(1).UNIT_PRICE & "|"
sDetail = sDetail & Format_Number(mReport(1).TOTAL_PRICE, 2, True) & "|"
sDetail = sDetail & Format_Number(mReport(1).CURRENT_PRICE, 2, True) & "|"
sDetail = sDetail & Format_Number(mReport(1).LAST_SALES_PRICE, 2, True) & "|"
sDetail = sDetail & mReport(1).FLAG_DISPOSAL_NAME & "|"
sDetail = sDetail & mReport(1).FLAG_APPROVE_NAME & "|"
sDetail = sDetail & Format_Number(mReport(1).PRICE_SALES, 2, True) & "|" & VSP_NEW_LINE

If lngTextHeight + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
   If mVSP.SaveFile Then
     If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If
   Call PrintFooter
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
   mVSP.NewPage
End If

'''Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, sHeader, sDetail, mCol, , , , , , True)
Call mVSP.AddTable_MAdj(CONST_FORMAT_DETAIL_TABLE, sDetail, mCol, "0|0|0.9|0.9|0.9|0.9|0.9|0|0|0|0|0|0|0|0")

'mVSP.DrawLine mVSP.MarginLeft, StartY, mVSP.MarginLeft, mVSP.currentY
'mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, StartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY

'แก้การตีเส้นข้างเพราะว่ามันไม่เท่ากับเส้นของ heder table
mVSP.DrawLine (mVSP.MarginLeft - 5), mStartY, (mVSP.MarginLeft - 5), mVSP.currentY
mVSP.DrawLine mVSP.PageWidth - (mVSP.MarginRight + 5), mStartY, mVSP.PageWidth - (mVSP.MarginRight + 5), mVSP.currentY

mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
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
   mReport(0).JN5_DOC_NO = mReport(1).JN5_DOC_NO
   mReport(0).Org_Name = mReport(1).Org_Name
   mReport(0).OFF_EQ_MAKE_NAME = mReport(1).OFF_EQ_MAKE_NAME
   mReport(0).ASSET_OFF_EQ_NAME = mReport(1).ASSET_OFF_EQ_NAME
   mReport(0).OFF_EQ_NO = mReport(1).OFF_EQ_NO
   mReport(0).Quantity = mReport(1).Quantity
   mReport(0).UNIT_PRICE = mReport(1).UNIT_PRICE
   mReport(0).TOTAL_PRICE = mReport(1).TOTAL_PRICE
   mReport(0).CURRENT_PRICE = mReport(1).CURRENT_PRICE
   mReport(0).LAST_SALES_PRICE = mReport(1).LAST_SALES_PRICE
   mReport(0).FLAG_DISPOSAL_NAME = mReport(1).FLAG_DISPOSAL_NAME
   mReport(0).FLAG_DISPOSAL = mReport(1).FLAG_DISPOSAL
   mReport(0).FLAG_APPROVE = mReport(1).FLAG_APPROVE
   mReport(0).FLAG_APPROVE_NAME = mReport(1).FLAG_APPROVE_NAME
   mReport(0).PRICE_SALES = mReport(1).PRICE_SALES
   
   
   mReport(1).No = pData(CONST_NO)
   mReport(1).ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   mReport(1).JN5_DOC_NO = pData(CONST_JN5_DOC_NO)
   mReport(1).Org_Name = pData(CONST_ORG_NAME)
   mReport(1).OFF_EQ_MAKE_NAME = pData(CONST_OFF_EQ_MAKE_NAME)
   mReport(1).ASSET_OFF_EQ_NAME = pData(CONST_ASSET_NAME)
   mReport(1).OFF_EQ_NO = pData(CONST_ITEM_NO)
   mReport(1).Quantity = pData(CONST_QUANTITY)
   mReport(1).UNIT_PRICE = pData(CONST_UNIT_PRICE)
   mReport(1).TOTAL_PRICE = pData(CONST_TOTAL_PRICE)
   mReport(1).CURRENT_PRICE = pData(CONST_CURRENT_PRICE)
   mReport(1).LAST_SALES_PRICE = pData(CONST_LAST_SALES_PRICE)
   mReport(1).FLAG_DISPOSAL_NAME = pData(CONST_FLAG_DISPOSAL_NAME)
   mReport(1).FLAG_DISPOSAL = pData(CONST_FLAG_DISPOSAL)
   mReport(1).FLAG_APPROVE = pData(CONST_FLAG_APPROVE)
   mReport(1).FLAG_APPROVE_NAME = pData(CONST_FLAG_APPROVE_NAME)
   mReport(1).PRICE_SALES = pData(CONST_PRICE_SALES)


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
Dim sCaption5 As String
Dim sHeader As String

If mPara("PRODUCT_TYPE") = PRODUCT_TYPE_SURVEY Then
    sCaption1 = "รายงานความคืบหน้าของบัญชีครุภัณฑ์สำรวจ ที่ควรจำหน่าย ในปีงบประมาณ " & mPara("BUDGET_YEAR")
Else
    sCaption1 = "รายงานความคืบหน้าของบัญชีครุภัณฑ์สำนักงาน ที่ควรจำหน่าย ในปีงบประมาณ " & mPara("BUDGET_YEAR")
End If
sCaption2 = "หน้าที่ " & mVSP.CurrentPage
sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")

With mVSP
      
     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder
      mOverleyY = .currentY
      Call PrintHeaderGlobal(mVSP, sCaption1, sCaption3, GetServerUserDate(True), , , "<15|^70|>15" & VSP_NEW_LINE, "<28|^44|>28" & VSP_NEW_LINE)
           
'     .FontName = G_FONTNAMETOP
'     .FontSize = G_FONTSIZETOP  ' 16
'     .TableBorder = tbNone
'     '=================  New Line ==================
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption1
'     .FontSize = G_FONTSIZEHEADER  '14
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption2 & vbCrLf
'     '=================  New Line ==================
''     .FontSize = G_FONTSIZETOP  ' 16
''     .FontBold = True
''     .TextAlign = taCenterTop
''     .Text = sCaption3
'     .FontSize = G_FONTSIZEHEADER  '14
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption4 & vbCrLf
'      '=================  New Line ==================
''     .FontSize = G_FONTSIZETOP  ' 16
''     .FontBold = True
''     .TextAlign = taCenterTop
''     .Text = sCaption5 & vbCrLf
'
'      'Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "||;", mCol, , , , , , True)
      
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
Dim sFlag As Boolean

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   
   .TableBorder = tbNone
   .FontSize = G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
      .TableBorder = tbNone
   If Trim$(mPara("ORG_CODE_TO")) <> "___-__" And Trim$(mPara("ORG_CODE_TO")) <> Trim$(mPara("ORG_CODE_FR")) Then
      sCaption1 = "เงื่อนไข : ศูนย์เครื่องจักรกล " & Trim$(mPara("ORG_CODE_FR"))
      sCaption1 = sCaption1 & " ถึง " & Trim$(mPara("ORG_CODE_TO"))
   Else
      sCaption1 = "เงื่อนไข : ศูนย์เครื่องจักรกล " & Trim$(mPara("ORG_CODE_FR")) & " : " & Trim$(mPara("ORG_NAME_FR"))
   End If
      Call .AddTable(CONST_FORMAT_HEADERCON_REPORT, sHeader, sCaption1 & "||" & VSP_NEW_LINE, mCol, , , , , , True)
   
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
Dim lngstartY As Long
Dim lngLineSpacing As Long
Dim i As Long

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
       
'   .TableBorder = tbColumns
'   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   '########################  Line 1 ##################################
  
''   sCaption = "ลำดับ|รหัส|หมายเลข|"
''   sCaption = sCaption & "ยี่ห้อ-รุ่น|หมายเลข|หมายเลข|"
''   sCaption = sCaption & "อายุใช้งาน|ใช้งาน |"
''   sCaption = sCaption & "ราคาซื้อ|ประเมินค่า|"
''   sCaption = sCaption & "หมายเลข;"
   
   sCaption = "ที่|||เลขที่ จน.5||||จำนวน|||"
   sCaption = sCaption & "ราคาที่เหลือ|ราคาขายทอด|ความเห็นของ คณะกรรมการ|ผลการอนุมัติ|ราคาขาย" & VSP_NEW_LINE
   .StartTable
   Call .AddTable(CONST_FORMAT_HEADER2_TABLE, sHeader, sCaption, mCol, , , , , , True)
'  Call DrawLineHorizonSpecial(mVSP, mCol, , , , , , True, CONST_FORMAT_HEADER1_TABLE, 2, 2)
'  Call DrawLineHorizonSpecial(mVSP, mCol, , , , , , True, CONST_FORMAT_HEADER1_TABLE, 6, 6)

   
   '########################  Line 2 ##################################
'  .TableBorder = tbColumns
   sCaption = "|รหัส|ชื่อศูนย์เครื่องจักรกล||ยี่ห้อ|ชื่อครุภัณฑ์|หมายเลขครุภัณฑ์||ต่อหน่วย|ราคารวม|||||||" & VSP_NEW_LINE
   
   Call .AddTable(CONST_FORMAT_HEADER2_TABLE, sHeader, sCaption, mCol, , , , , , True)
   
'   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.MarginLeft, mVSP.currentY
'   .DrawLine mVSP.PageWidth - mVSP.MarginRight, lngstartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY

   Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
   Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
   Call .TableCell(2, tcRowSpan, 1, 8, 2, 8)
   Call .TableCell(2, tcRowSpan, 1, 11, 2, 11)
   Call .TableCell(2, tcRowSpan, 1, 12, 2, 12)
   Call .TableCell(2, tcRowSpan, 1, 13, 2, 13)
   Call .TableCell(2, tcRowSpan, 1, 14, 2, 14)
   Call .TableCell(2, tcRowSpan, 1, 15, 2, 15)
   Call .TableCell(2, tcColSpan, 1, 2, 1, 3)
   Call .TableCell(3, tcColSpan, 1, 5, 1, 7)
   Call .TableCell(2, tcColSpan, 1, 9, 1, 10)
   Call .TableCell("ศูนย์เครื่องจักรกล", tcText, 1, 2)
   Call .TableCell("รายการ", tcText, 1, 5)
   Call .TableCell("ราคาที่ซื้อหรือได้มา", tcText, 1, 9)
   Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 15)
   .EndTable
   
   .LineSpacing = lngLineSpacing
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
   Call PrintHeaderCondition
End If

If Not mCancelPrintHeaderTable Then
   Call PrintHeaderTable
'   Call PrintFooter
End If

If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
End If

   mStartY = mVSP.currentY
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
      .currentY = mVSP.PageHeight - (mVSP.MarginBottom + lngTextHeight)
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


