VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSF801"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSF801"
Private Const SCREEN_ID As String = "EMSF801"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private mTotal(0) As Double

Private Type TypeMachine

   No As String
   JN1_ID As String
   BUDGET_YEAR As String
   FLAG_YEARLY As String
   DOC_DATE As String
   COMMITTEE_NAME1 As String
   COMMITTEE_NAME2 As String
   COMMITTEE_NAME3 As String
   CREATE_USER As String
   CREATE_DATETIME As String
   UPDATE_USER As String
   UPDATE_DATETIME As String
   ROW_COUNT As String
   COL_COUNT As String
   JN1_D_ID As String
   DOH_ID As String
   DOH_NO As String
   EQUIP_NAME As String
   FLAG_EQUIP_AUDIT As String
   UNIT_PRICE As String
   Remark As String
   doc_no As String

   
End Type

Private mReport() As TypeMachine


Private Const CONST_FORMAT_HEADER_REPORT = "<20|^20|>60" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_COMMITTE_REPORT = "^20|>14|^33|<33" & VSP_NEW_LINE
Private Const CONST_FORMAT_COMMITTE_REPORT_2 = "^20|>14|^33|<33" & VSP_NEW_LINE
Private Const CONST_FORMAT_DOC_DATE_REPORT = "^25|>25|>50" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE = "^3|^10|^6|^6|^8" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = "^3|<10|^6|>6|<8" & VSP_NEW_LINE

Private mOverleyY As Double
Private mCArray As CgrdArray

Private Const CONST_COL_COUNT = 20
Private Const CONST_NO = 0
Private Const CONST_JN1_ID = 1
Private Const CONST_BUDGET_YEAR = 2
Private Const CONST_FLAG_YEARLY = 3
Private Const CONST_DOC_DATE = 4
Private Const CONST_COMMITTEE_NAME1 = 5
Private Const CONST_COMMITTEE_NAME2 = 6
Private Const CONST_COMMITTEE_NAME3 = 7
Private Const CONST_CREATE_USER = 8
Private Const CONST_CREATE_DATETIME = 9
Private Const CONST_UPDATE_USER = 10
Private Const CONST_UPDATE_DATETIME = 11
Private Const CONST_JN1_D_ID = 12
Private Const CONST_DOH_ID = 13
Private Const CONST_DOH_NO = 14
Private Const CONST_EQUIP_NAME = 15
Private Const CONST_FLAG_EQUIP_AUDIT = 19
Private Const CONST_UNIT_PRICE = 16
Private Const CONST_REMARK = 17
Private Const CONST_DOC_NO = 18

 

Private Const CONST_MAX_ROW = 16
Private lngTextHeight As Long
Private mStartYofHeader As Double
Private Const CONST_HEIGHT_COMMITEE = 4800 'For font 14
Private mDate As String
Private mCOMMITTEE_NAME1 As String
Private mCOMMITTEE_NAME2 As String
Private mCOMMITTEE_NAME3 As String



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
   Set mCArray = RHS
   Call mCArray.init(CONST_COL_COUNT)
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

   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .PaperSize = pprA4
   .Orientation = orPortrait
'   .FontName = G_FONTNAMEDETAIL
'   .FontSize = G_FONTSIZEDETAIL
'   .FontBold = G_FONTBOLDDETAIL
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

Dim in_Org_ID As String
Dim in_JN1_ID As String
Dim in_DOC_NO As String
Dim in_ORG_NAME As String

Dim out_JN1_ID As String
Dim out_BUDGET_YEAR As String
Dim out_FLAG_YEARLY As String
Dim out_DOC_DATE As String
Dim out_COMMITTEE_NAME1 As String
Dim out_COMMITTEE_NAME2 As String
Dim out_COMMITTEE_NAME3 As String
Dim out_CREATE_USER As String
Dim out_CREATE_DATETIME As String
Dim out_UPDATE_USER As String
Dim out_UPDATE_DATETIME As String
Dim out_ROW_COUNT As String
Dim out_COL_COUNT As String
Dim out_JN1_D_ID As String
Dim out_DOH_ID As String
Dim out_DOH_NO As String
Dim out_EQUIP_NAME As String
Dim out_FLAG_EQUIP_AUDIT As String
Dim out_UNIT_PRICE As String
Dim out_REMARK As String
Dim out_DOC_NO As String

Dim lng_JN1_ID As Long
Dim lng_BUDGET_YEAR As Long
Dim lng_FLAG_YEARLY As Long
Dim lng_doc_date As Long
Dim lng_COMMITTEE_NAME1 As Long
Dim lng_COMMITTEE_NAME2 As Long
Dim lng_COMMITTEE_NAME3 As Long
Dim lng_CREATE_USER As Long
Dim lng_CREATE_DATETIME As Long
Dim lng_UPDATE_USER As Long
Dim lng_UPDATE_DATETIME As Long
Dim lng_ROW_COUNT As Long
Dim lng_COL_COUNT As Long
Dim lng_JN1_D_ID As Long
Dim lng_DOH_ID As Long
Dim lng_DOH_NO As Long
Dim lng_EQUIP_NAME As Long
Dim lng_FLAG_EQUIP_AUDIT As Long
Dim lng_UNIT_PRICE As Long
Dim lng_REMARK As Long
Dim lng_DOC_NO As Long

Dim mServiceName As String
Dim blnEOF As Boolean

preview_report = False
   in_Org_ID = Trim$(mPara("ORG_ID"))
   in_DOC_NO = Trim$(mPara("DOC_NO"))
   in_ORG_NAME = Trim$(mPara("ORG_NAME"))
'   in_DISPOSAL_TYPE = Trim$(mPara("DISPOSAL_TYPE"))

   
'   If Not GetDefineAge Then GoTo BEFORE_EXIT
   
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "E") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_NAME", in_ORG_NAME) Then GoTo BEFORE_EXIT
      
   
   mServiceName = "E8_GetJN1"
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
   
   out_JN1_ID = SASDGetValue(gSaSc, rcode, "JN1_ID")
   out_BUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   out_FLAG_YEARLY = SASDGetValue(gSaSc, rcode, "FLAG_YEARLY")
   out_DOC_DATE = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   out_COMMITTEE_NAME1 = SASDGetValue(gSaSc, rcode, "COMMITTEE_NAME1")
   out_COMMITTEE_NAME2 = SASDGetValue(gSaSc, rcode, "COMMITTEE_NAME2")
   out_COMMITTEE_NAME3 = SASDGetValue(gSaSc, rcode, "COMMITTEE_NAME3")
   out_CREATE_USER = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   out_CREATE_DATETIME = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   out_UPDATE_USER = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   out_UPDATE_DATETIME = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   mDate = ThaiDate(out_DOC_DATE)
   mCOMMITTEE_NAME1 = out_COMMITTEE_NAME1
   mCOMMITTEE_NAME2 = out_COMMITTEE_NAME2
   mCOMMITTEE_NAME3 = out_COMMITTEE_NAME3
   
  
   lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim mReport(1) As TypeMachine
   
   lng_JN1_ID = 1: lng_BUDGET_YEAR = 1: lng_FLAG_YEARLY = 1
   lng_doc_date = 1: lng_COMMITTEE_NAME1 = 1: lng_COMMITTEE_NAME2 = 1
   lng_COMMITTEE_NAME3 = 1: lng_CREATE_USER = 1: lng_CREATE_DATETIME = 1: lng_UPDATE_USER = 1
   lng_UPDATE_DATETIME = 1: lng_ROW_COUNT = 1: lng_COL_COUNT = 1: lng_JN1_D_ID = 1
   lng_DOH_ID = 1: lng_DOH_NO = 1: lng_EQUIP_NAME = 1: lng_FLAG_EQUIP_AUDIT = 1
   lng_UNIT_PRICE = 1: lng_REMARK = 1: lng_DOC_NO = 1
   
Call SET_FormatPage
mVSP.newlineSymbol = VSP_NEW_LINE
mVSP.TableSep = VSP_TABLE_SEP
mVSP.StartDoc
mVSP.FontName = G_FONTNAMEDETAIL
mVSP.FontSize = G_FONTSIZEDETAIL
mVSP.FontBold = G_FONTBOLDDETAIL
mVSP.TableBorder = tbColumns

For i = 0 To lngRowCount - 1

   pData(CONST_NO) = i + 1
   pData(CONST_EQUIP_NAME) = SASDGetValue_Array(gSaSc, rcode, "EQUIP_NAME", i)
   pData(CONST_DOH_NO) = Format_Machine(SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i), True)
   pData(CONST_UNIT_PRICE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "UNIT_PRICE", i), 2, True)
   pData(CONST_REMARK) = SASDGetValue_Array(gSaSc, rcode, "REMARK", i)
'   pData(CONST_DOC_DATE) = GetParam(out_DOC_DATE, lng_DOC_DATE, blnEOF)
   pData(CONST_DOH_ID) = SASDGetValue_Array(gSaSc, rcode, "DOH_ID", i)
   pData(CONST_JN1_D_ID) = SASDGetValue_Array(gSaSc, rcode, "JN1_D_ID", i)
   pData(CONST_FLAG_EQUIP_AUDIT) = SASDGetValue_Array(gSaSc, rcode, "FLAG_EQUIP_AUDIT", i)
   
   
'   pData(CONST_EQ_NAME) = Trim$(pData(CONST_EQ_TYPE_NAME) & "  " & pData(CONST_EQ_CAP_NAME))
   
   
   Call GetData(pData)
   Call PrintDetail(i)
Next
'Call PrintTotal
Call PrintCommitte
mVSP.EndDoc
Call PrintOverlayPageNo(mVSP, , mOverleyY)
'///////////////////////////////  EndDoc  ///////////////////////////////////

preview_report = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   Err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Sub PrintCommitte()
On Error GoTo ErrHandle
Dim sDetail As String
Dim sHeader As String
Dim sMonth As String, sDay As String
Dim sYear As String
Dim lngLineSpacing As Long
Dim tblBorder As TableBorderSettings
Dim i As Long
If mDate <> "" Then
   sYear = Right$(mDate, 4)
   sMonth = Mid$(mDate, 4, 2)
   sDay = Left$(mDate, 2)
   sMonth = LongMonthTH(val(sMonth))
End If
   tblBorder = mVSP.TableBorder
   mVSP.TableBorder = tbNone
   mCancelPrintHeaderTable = True
   
   'If (lngTextHeight * 8) > ((mVSP.PageHeight - mVSP.MarginBottom) - mVSP.currentY) Then
   '   mVSP.NewPage
   '   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "|||;", mCol)
   '   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "|||;", mCol)
   '   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "|||;", mCol)
   'End If
   
   '/* Check have space for print Commitee ?
   If mVSP.currentY + CONST_HEIGHT_COMMITEE > mVSP.PageHeight - mVSP.MarginBottom Then
      For i = 1 To 6
         Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, i, mStartYofHeader, mVSP.currentY)
      Next i
      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'bottom line
      mVSP.NewPage
   End If
   
   'set Y from bottom
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom - CONST_HEIGHT_COMMITEE
   For i = 1 To 6
      Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, i, mStartYofHeader, mVSP.currentY)
   Next i
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'bottom line
   Call PrintTotal
   '*/
   
   
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "|||" & VSP_NEW_LINE, mCol)
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "|||" & VSP_NEW_LINE, mCol)
   
   If mDate = "" Then
   sDetail = "||วันที่  " & "" & "  เดือน  " & "" & "  พ.ศ. " & ""
   Else
   sDetail = "||วันที่  " & val(sDay) & "  เดือน  " & sMonth & "  พ.ศ. " & sYear
   End If
   Call mVSP.AddTable(CONST_FORMAT_DOC_DATE_REPORT, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   sDetail = "...................................................."
   sDetail = "|ลงนาม |" & sDetail & "|ประธานกรรมการตรวจสอบพัสดุ"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   sDetail = mCOMMITTEE_NAME1
   sDetail = "|(|" & sDetail & "|) ประจำปี หรือที่แต่งตั้งขึ้น"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT_2, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   sDetail = "...................................................."
   sDetail = "|ลงนาม |" & sDetail & "|กรรมการ"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   sDetail = mCOMMITTEE_NAME2
   sDetail = "|(|" & sDetail & "|)"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT_2, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   sDetail = "...................................................."
   sDetail = "|ลงนาม |" & sDetail & "|กรรมการ"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   sDetail = mCOMMITTEE_NAME3
   sDetail = "|(|" & sDetail & "|)"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT_2, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "|||" & VSP_NEW_LINE, mCol)
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "|||" & VSP_NEW_LINE, mCol)
   
   mVSP.TableBorder = tblBorder

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCommitte")
   Err.Raise gErrhandler.LastErrNo, "PrintCommitte", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTotal()
On Error GoTo ErrHandle
Dim sDetail As String
Dim sHeader As String
Dim StartY As Long

   
   mVSP.TableBorder = tbColumns
   
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   sDetail = "||รวม|" & Format_Number(CStr(mTotal(0)), 2, True) & "|" & VSP_NEW_LINE
   
   'If lngTextHeight + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
   '   mVSP.NewPage
   'End If
   StartY = mVSP.currentY
   Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, sHeader, sDetail, mCol)
   
   mVSP.DrawLine mVSP.MarginLeft, StartY, mVSP.MarginLeft, mVSP.currentY 'left
   mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, StartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'right
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'bottom
   
   mVSP.TableBorder = tbNone
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub

Private Sub GetData(pData() As String)
On Error GoTo ErrHandle


   mReport(0).No = mReport(1).No
   mReport(0).EQUIP_NAME = mReport(1).EQUIP_NAME
   mReport(0).DOH_NO = mReport(1).DOH_NO
   mReport(0).UNIT_PRICE = mReport(1).UNIT_PRICE
   mReport(0).Remark = mReport(1).Remark
   mReport(0).DOC_DATE = mReport(1).DOC_DATE
   mReport(0).COMMITTEE_NAME1 = mReport(1).COMMITTEE_NAME1
   mReport(0).COMMITTEE_NAME2 = mReport(1).COMMITTEE_NAME2
   mReport(0).COMMITTEE_NAME3 = mReport(1).COMMITTEE_NAME3
     
   mReport(1).No = pData(CONST_NO)
   mReport(1).EQUIP_NAME = pData(CONST_EQUIP_NAME)
   mReport(1).DOH_NO = pData(CONST_DOH_NO)
   mReport(1).UNIT_PRICE = pData(CONST_UNIT_PRICE)
   mReport(1).Remark = pData(CONST_REMARK)
   mReport(1).DOC_DATE = pData(CONST_DOC_DATE)
   mReport(1).COMMITTEE_NAME1 = pData(CONST_COMMITTEE_NAME1)
   mReport(1).COMMITTEE_NAME2 = pData(CONST_COMMITTEE_NAME2)
   mReport(1).COMMITTEE_NAME3 = pData(CONST_COMMITTEE_NAME3)
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub
Private Sub PrintDetail(ByVal Index As Long)
On Error GoTo ErrHandle
Dim sDetail As String
Dim sHeader As String
Dim StartY As Long
Dim lngMaxRow As Long

lngMaxRow = val(mVSP.CurrentPage) * val(CONST_MAX_ROW)

'If Index > lngMaxRow Then   'check ว่า จำนวน record มากกว่าในแต่ละหน้าหรือยัง
'   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'   mVSP.NewPage
'End If

If mVSP.currentY + CONST_HEIGHT_COMMITEE > mVSP.PageHeight - mVSP.MarginBottom Then
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'bottom line
   mVSP.NewPage
End If

StartY = mVSP.currentY

sDetail = mReport(1).No & "|" & mReport(1).EQUIP_NAME & "|"
sDetail = sDetail & mReport(1).DOH_NO & "|" & mReport(1).UNIT_PRICE & "|" & mReport(1).Remark & VSP_NEW_LINE


Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, sHeader, sDetail, mCol)

If Index = 1 Then lngTextHeight = mVSP.currentY - StartY   ' เก็บความสูงของ text

mVSP.DrawLine mVSP.MarginLeft, StartY, mVSP.MarginLeft, mVSP.currentY 'left line
mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, StartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'right line

'If mVSP.TextHei + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
'   mVSP.NewPage
'End If

'mTotal(0) = mTotal(0) + val(Format_Number(mCArray.data(Index, CONST_UNIT_PRICE), 2, False))
mTotal(0) = mTotal(0) + val(Format_Number(mReport(1).UNIT_PRICE, 2, False))
   
  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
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
Dim strDate As String

If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ในเงินทุน
   sCaption1 = gBudgetEquipType.NonGov_Desc & "ค่าเครื่องจักรกล"
Else
   sCaption1 = gBudgetEquipType.Gov_Desc & "ค่าเครื่องจักรกล"
End If
sCaption2 = "หน้าที่ " & mVSP.CurrentPage

If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ในเงินทุน
   sCaption3 = "บัญชีเครื่องจักรกล ที่ควรจำหน่าย" & "(จน.1)"
Else
   sCaption3 = "บัญชีเครื่องจักรกล ที่ควรจำหน่าย"
End If

sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
sCaption5 = "เลขที่บันทึกข้อความ : " & mPara("DOC_NO")

With mVSP
      
     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder
     
      .FontName = G_FONTNAMETOP
      strDate = GetServerUserDate(True)
      mOverleyY = .currentY
      Call PrintHeaderGlobal(mVSP, sCaption1, sCaption3, strDate)
      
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
'     .FontSize = G_FONTSIZETOP  ' 16
'     .FontBold = True
'     .TextAlign = taCenterTop
'     .Text = sCaption3
'     .FontSize = G_FONTSIZEHEADER  '14
'     .FontBold = False
'     .TextAlign = taRightTop
'     .Text = sCaption4 & vbCrLf
     
     '=================  New Line ==================
     .FontSize = 16  '14
     .FontBold = True
      Call .AddTable(CONST_FORMAT_FOOTER_REPORT, sHeader, "|" & mPara("ORG_NAME") & " (" & mPara("ORG_CODE") & ")" & "|" & VSP_NEW_LINE, mCol)
     
     .FontSize = G_FONTSIZEHEADER  '14
     .FontBold = False
      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "||" & sCaption5 & VSP_NEW_LINE, mCol)
      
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
Dim sHeader As String
Dim lngstartY As Long

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   lngstartY = .currentY
   
   
   .FontName = G_FONTNAMEHEADER
   .FontSize = G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
       
   mStartYofHeader = .currentY
       
       
   .TableBorder = tbColumns
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   '########################  Line 1 ##################################
   sCaption = "ลำดับที่|ชื่อ|หมายเลขเครื่อง" & vbCrLf & "จักรกล|ราคาซื้อ หรือ ได้มา" & vbCrLf & "(บาท)|หมายเหตุ" & VSP_NEW_LINE
   
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol, , , , , False)
   
   
   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.MarginLeft, mVSP.currentY
   .DrawLine mVSP.PageWidth - mVSP.MarginRight, lngstartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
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

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

If Not mCancelPrintHeaderReport Then
   Call PrintHeaderReport
End If

If Not mCancelPrintHeaderTable Then
   Call PrintHeaderTable
End If

Call PrintFooter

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
   
'      lngFSize = .FontSize
'      blnFBold = .FontBold
'      tblBorder = .TableBorder
'
'      .FontName = G_FONTNAMEBOTTOM
'      .FontSize = G_FONTSIZEBOTTOM
'      .FontBold = G_FONTBOLDBOTTOM
'
'      yy = mVSP.currentY
'      XX = mVSP.currentX
'      .currentX = mVSP.MarginLeft
'      .currentY = mVSP.PageHeight - mVSP.MarginBottom + mVSP.TextHei
'      .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'      .TextAlign = taLeftMiddle
'      .Text = "รหัสรายงาน : " & SCREEN_ID
'      .TextAlign = taCenterMiddle
'      .Text = "กรมทางหลวง"
'      .TextAlign = taRightMiddle
'      .Text = "ผู้พิมพ์ : " & gUser.UserName
'      .currentX = XX
'      .currentY = yy
'
'      .FontSize = lngFSize
'      .FontBold = blnFBold
'      .TableBorder = tblBorder
      
   End With
   
   
End Sub

