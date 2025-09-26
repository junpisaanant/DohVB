VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR707"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const SCREEN_ID = "EMSR707"
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String
Private mCol() As Long
Private curY As Long
Private Const MODULE_NAME As String = "clsRptEMSR707"
Private Const FRMT_REPORT1 = "^100|" & VSP_NEW_LINE
Private Const FRMT_TABLE1 = "^4|^7|^5|^17|^22|^8|^9|^10|^8|^10" & VSP_NEW_LINE
Private Const FRMT_DATA = "^4|^7|^5|<17|<22|^8|<9|>10|>8|>10" & VSP_NEW_LINE

Private mAgrd As CGrdArray

Private m_REPORT_ORG_CODE_FR As String
Private m_REPORT_ORG_CODE_TO As String
Private m_BUDGET_YEAR As String
Private m_PAYMENT_PERIOD As String
Private m_PART_TYPE_CODE_FR As String
Private m_PART_TYPE_CODE_TO As String

Private m_Org_Code As String
Private m_Org_Name As String
Private m_OrgP_Code As String
Private m_OrgP_Name As String

Private m_ExportOrgCol As String
Private m_ExportOrgPcol As String

Private m_SumTotal() As Double
Private m_SumTotalAll() As Double

Private Const C_Column = 22
Private Const Org_ID = 0
Private Const Org_Code = 1
Private Const Org_Name = 2
Private Const Parent_Org_ID = 3
Private Const Parent_Org_Code = 4
Private Const Parent_Org_Name = 5
Private Const PART_ID = 6
Private Const PART_CODE = 7
Private Const PART_NAME = 8
Private Const MAKE_ID = 9
Private Const make_code = 10
Private Const MAKE_NAME = 11
Private Const REMAIN_QTY = 12
Private Const c_Date = 13
Private Const PRICE = 14
Private Const PART_TYPE_ID = 15
Private Const PART_TYPE_CODE = 16
Private Const PART_TYPE_NAME = 17
Private Const UNIT_ID = 18
Private Const UNIT_CODE = 19
Private Const UNIT_SHORT_NAME = 20
Private Const TOT_PRICE = 21


Public Property Let c_REPORT_ORG_CODE_FR(pValue As String)
   m_REPORT_ORG_CODE_FR = pValue
End Property
Public Property Let c_REPORT_ORG_CODE_TO(pValue As String)
   m_REPORT_ORG_CODE_TO = pValue
End Property
Public Property Let C_BUDGET_YEAR(pValue As String)
   m_BUDGET_YEAR = pValue
End Property
Public Property Let C_PAYMENT_PERIOD(pValue As String)
   m_PAYMENT_PERIOD = pValue
End Property

Public Property Let C_PART_TYPE_CODE_FR(pValue As String)
   m_PART_TYPE_CODE_FR = pValue
End Property

Public Property Let C_PART_TYPE_CODE_TO(pValue As String)
   m_PART_TYPE_CODE_TO = pValue
End Property

Public Property Set SetVsp(RHS As SVSP)
   Set mVSP = RHS
End Property

Public Property Get GetVSP() As SVSP
   Set GetVSP = mVSP
End Property

Public Property Let ReportName(pValue As String)
   mReportName = pValue
End Property

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   If mVSP.SaveFile Then
     If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If


   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิดล่าง
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา
   
   Call PrintFooter
   
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
   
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

   Call PrintHeadReport
   Call PrintHeaderTable
   
   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_newpage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_newpage", gErrhandler.LastErrMsg
End Sub
Private Sub Class_Initialize()
On Error GoTo ErrHandle
   Set mAgrd = New CGrdArray
   Call mAgrd.Init(C_Column)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Set mAgrd = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pcol() As Long
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim mb As Long
Dim strPrint  As String
   tb = mVSP.TableBorder
   fz = mVSP.FontSize
   fb = mVSP.FontBold
   mb = mVSP.MarginBottom

   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.FontSize = G_FONTSIZEBOTTOM
   mVSP.FontBold = G_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 100
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.currentX = XX
   mVSP.currentY = yy

   mVSP.MarginBottom = mb
   mVSP.TableBorder = tb
   mVSP.FontSize = fz
   mVSP.FontBold = fb
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeadReport()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim tmpstr As String
Dim tmpstr2 As String
Dim pcol() As Long
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.FontName = G_FONTNAMETOP
   With mVSP
      .FontSize = 16
      .FontBold = True
      .TableBorder = tbNone
'      .TextAlign = taCenterTop
'      .Text = "บัญชีรายการพัสดุคงเหลือประจำงวด เรียงตามศูนย์เครื่องจักรกล"

         If m_PAYMENT_PERIOD = "12" Then
            tmpstr = "ประจำงวดที่ 12 เดือน มีนาคม " & m_BUDGET_YEAR
         ElseIf m_PAYMENT_PERIOD = "24" Then
            tmpstr = "ประจำงวดที่ 24 เดือน กันยายน " & m_BUDGET_YEAR
         End If
         
         If gCurrBudgetEquipType = "F" Then
            tmpstr2 = "เงินทุนหมุนเวียน"
         ElseIf gCurrBudgetEquipType = "B" Then
            tmpstr2 = "เงินงบประมาณ"
         End If


      .StartTable
         Call .AddTable(">10|^80|>10" & VSP_NEW_LINE, "", "|บัญชีรายการพัสดุคงเหลือประจำงวด เรียงตามศูนย์เครื่องจักรกล|กรมทางหลวง" & VSP_NEW_LINE, pcol)
         Call .TableCell(10, tcFontSize, 1, 3)
         Call .TableCell(False, tcFontBold, 1, 3)
      .EndTable
      
      
      .FontSize = 14
      .FontBold = True
      
      Call .AddTable("<10|^80|<10" & VSP_NEW_LINE, tmpstr2 & "|" & tmpstr & "|", tmpstr, pcol)




      .StartTable
         .CancelPrintFile = True
         Call .AddTable("<30|^40|>30" & VSP_NEW_LINE, "ศูนย์เครื่องจักรกล : [" & m_Org_Code & "] " & m_Org_Name & "|" & "สังกัด : [" & m_OrgP_Code & "] " & m_OrgP_Name & "|" & "วันที่ " & Format(GetServerUserDate(True), "DD/MM/YYYY"), tmpstr, pcol)
         If mVSP.CurrentPage = 1 Then mVSP.CancelPrintFile = False
         
         Call .TableCell(10, tcFontSize, 1, 3)
         Call .TableCell(False, tcFontBold, 1, 3)
      .EndTable
       
'      .FontSize = 10
'      .FontBold = False
'      .TextAlign = taRightTop
'      .Text = "กรมทางหลวง"
      .FontSize = 14
      .FontBold = True
      .TextAlign = taLeftTop
'      If gCurrBudgetEquipType = "F" Then
'         .Text = "เงินทุนหมุนเวียน"
'      ElseIf gCurrBudgetEquipType = "B" Then
'         .Text = "เงินงบประมาณ"
'      End If

      .FontSize = 14
      .FontBold = True
      .TextAlign = taCenterTop
'      If gCurrBudgetEquipType = "F" Then
'         If m_PAYMENT_PERIOD = "12" Then
'            .Text = "ประจำงวดที่ 12 เดือน มีนาคม " & m_BUDGET_YEAR
'         ElseIf m_PAYMENT_PERIOD = "24" Then
'            .Text = "ประจำงวดที่ 24 เดือน กันยายน " & m_BUDGET_YEAR
'         End If
'      ElseIf gCurrBudgetEquipType = "B" Then
'         If m_PAYMENT_PERIOD = "12" Then
'            .Text = "ประจำงวดที่ 12 เดือน มีนาคม " & m_BUDGET_YEAR
'         ElseIf m_PAYMENT_PERIOD = "24" Then
'            .Text = "ประจำงวดที่ 24 เดือน กันยายน " & m_BUDGET_YEAR
'         End If
'      End If
'
'      .FontSize = 10
'      .FontBold = False
'      .TextAlign = taRightTop
'      .Text = " "
'
'      .FontSize = 14
'      .FontBold = True
'      .TextAlign = taLeftTop
'      .Text = "ศูนย์เครื่องจักรกล : [" & m_Org_Code & "] " & m_Org_Name
'
'      .FontSize = 14
'      .FontBold = True
'      .TextAlign = taCenterTop
'      .Text = "สังกัด : [" & m_OrgP_Code & "] " & m_OrgP_Name
'
'      .FontSize = 10
'      .FontBold = False
'      .TextAlign = taRightTop
'      .Text = "วันที่ " & Format(GetServerUserDate(True), "DD/MM/YYYY")
'
'      .FreeLine

   End With
   mVSP.FontBold = fb
   mVSP.FontSize = fz
   mVSP.TableBorder = tb
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeadReport", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim tmpstr As String
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.TableBorder = tbColumns
   mVSP.FontSize = 10
   mVSP.FontBold = True

   curY = mVSP.currentY
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.PageWidth - mVSP.MarginRight, curY)  'เส้นปิดบน
   tmpstr = "ลำดับ|รหัส|รหัส|หมายเลขพัสดุ|ชื่อพัสดุ|วันที่รับจ่าย|หน่วยนับ|ราคาต่อหน่วย|จำนวน|ราคารวม" & VSP_NEW_LINE
   Call mVSP.AddExportCol("สังกัด[ศูนย์เครื่องจักรกล]|ศูนย์เครื่องจักรกล|")
   Call mVSP.AddTable(FRMT_TABLE1, "", tmpstr, mCol())

   tmpstr = "ที่|ยี่ห้อ|พัสดุ|||ครั้งหลังสุด|||คงเหลือ|" & VSP_NEW_LINE
   Call mVSP.AddExportCol(" | |")
   Call mVSP.AddTable(FRMT_TABLE1, "", tmpstr, mCol())

   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิดล่าง
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา
   curY = mVSP.currentY

   mVSP.FontBold = fb
   mVSP.FontSize = fz
   mVSP.TableBorder = tb

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeadTable", gErrhandler.LastErrMsg
End Sub

Private Function GetData(Optional Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RecordCount As Long
Dim lngRowCount As Long
Dim i As Long
Dim pData() As String
Dim strPrint As String
Dim pcol() As Long
Dim pMsgThai As String
   GetData = False

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPORT_ORG_CODE_FR", m_REPORT_ORG_CODE_FR) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPORT_ORG_CODE_TO", m_REPORT_ORG_CODE_TO) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", m_BUDGET_YEAR) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "PAYMENT_PERIOD", m_PAYMENT_PERIOD) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_CODE_FR", m_PART_TYPE_CODE_FR) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_CODE_TO", m_PART_TYPE_CODE_TO) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E7_RepEMSR707", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   
   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   

   
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
      GetData = True
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      If val(sData) >= RET_INVALID_PRECONDITION Then
         sData = gSASc.SASDGetValue(rcode, RET_MSG)
         pMsgThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
         Call GetResMsg(0, GetMsg(Load_Data_Fail, "ไม่ใช่หน่วยงานส่วนกลาง"), sData, vbCritical, MSG_TITLE_CRITICAL)
      Else
         sData = gSASc.SASDGetValue(rcode, RET_MSG)
         Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      End If
      GoTo BEFORE_EXIT
   End If
         
   RecordCount = val(gSASc.SASDGetValue(rcode, row_count))
   If RecordCount > 0 Then
      ReDim pData(0 To C_Column - 1)
   End If
   For i = 0 To RecordCount - 1
   
      Call GetData_Record_Array(gSASc, rcode, pData, i)
      Call mAgrd.Add(pData)
   Next i
   GetData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Public Function ShowData() As Boolean
On Error GoTo ErrHandle
Dim RecordCount As Long
Dim tmpstr As String
Dim i As Long
Dim Row_index As Long
Dim pTotalPrice As Double
   mVSP.Orientation = orLandscape
   mVSP.MarginLeft = 600
   mVSP.MarginRight = 600
   mVSP.MarginBottom = 700
   mVSP.MarginTop = 600
   mVSP.FontSize = 12
   mVSP.TableBorder = tbColumns
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
   ReDim m_SumTotal(REMAIN_QTY To TOT_PRICE) As Double
   ReDim m_SumTotalAll(REMAIN_QTY To TOT_PRICE) As Double
   RecordCount = mAgrd.ItemCount
   If RecordCount > 0 Then
      m_Org_Code = mAgrd.data(1, Org_Code)
      m_Org_Name = mAgrd.data(1, Org_Name)
      m_OrgP_Code = mAgrd.data(1, Parent_Org_Code)
      m_OrgP_Name = mAgrd.data(1, Parent_Org_Name)
      
      m_ExportOrgCol = "[" & m_Org_Code & "]" & Space(1) & m_Org_Name
      m_ExportOrgPcol = "[" & m_OrgP_Code & "]" & Space(1) & m_OrgP_Name
      
   End If
   
   m_SumTotalAll(REMAIN_QTY) = 0
   m_SumTotalAll(TOT_PRICE) = 0
   
   mVSP.StartDoc
      For i = 1 To RecordCount
         
         If m_Org_Code <> mAgrd.data(i, Org_Code) Then
            Call Print_total
            m_SumTotal(REMAIN_QTY) = 0
            m_SumTotal(TOT_PRICE) = 0
            Row_index = 0
            m_Org_Code = mAgrd.data(i, Org_Code)
            m_Org_Name = mAgrd.data(i, Org_Name)
            m_OrgP_Code = mAgrd.data(i, Parent_Org_Code)
            m_OrgP_Name = mAgrd.data(i, Parent_Org_Name)
            m_ExportOrgCol = "[" & m_Org_Code & "]" & Space(1) & m_Org_Name
            m_ExportOrgPcol = "[" & m_OrgP_Code & "]" & Space(1) & m_OrgP_Name
            mVSP.NewPage
            
         End If
         Row_index = Row_index + 1
         tmpstr = aPipe(Row_index) & aPipe(mAgrd.data(i, make_code)) & aPipe(mAgrd.data(i, PART_TYPE_CODE))
         tmpstr = tmpstr & aPipe(mAgrd.data(i, PART_CODE)) & aPipe(mAgrd.data(i, PART_NAME))
         tmpstr = tmpstr & aPipe(ThaiDate(mAgrd.data(i, c_Date))) & aPipe(mAgrd.data(i, UNIT_SHORT_NAME))
         tmpstr = tmpstr & aPipe(mAgrd.data(i, PRICE), "#,##0.00") & aPipe(mAgrd.data(i, REMAIN_QTY), "#,##0")
         pTotalPrice = val(mAgrd.data(i, PRICE)) * val(mAgrd.data(i, REMAIN_QTY))
'         tmpstr = tmpstr & Format$(val(mAgrd.data(i, PRICE)) * val(mAgrd.data(i, REMAIN_QTY)), "#,##0.00") & ";"
         tmpstr = tmpstr & Format$(pTotalPrice, "#,##0.00") & VSP_NEW_LINE
         Call mVSP.AddExportCol(m_ExportOrgPcol & "|" & m_ExportOrgCol & "|")
         Call mVSP.AddTable(FRMT_DATA, "", tmpstr, mCol())
         
         m_SumTotal(REMAIN_QTY) = m_SumTotal(REMAIN_QTY) + mAgrd(i, REMAIN_QTY)
         m_SumTotal(TOT_PRICE) = m_SumTotal(TOT_PRICE) + Format(pTotalPrice, "###0.00")
         
      Next i
   
   Call Print_total
   Call Print_TotalAll
   
   mVSP.EndDoc
      Call PrintOverlayPageNo(mVSP, , 840)
   ShowData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function


Private Function aPipe(aData As Variant, Optional pformat As String) As String
Dim pData As String
      If pformat <> "" Then
         pData = Format$(aData, pformat)
      Else
         pData = aData
      End If
      aPipe = pData & "|"
End Function
Private Function N02Dash(pString As Variant, Optional pformat As String, Optional ReplaceStr As String = "-") As String
On Error GoTo ErrHandle
   If val(Replace(pString, ",", "")) = 0 Then
      N02Dash = ReplaceStr
   Else
      If Len(pformat) > 0 Then
         N02Dash = Format$(pString, pformat)
      Else
         N02Dash = pString
      End If
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "N02Dash")
   Err.Raise gErrhandler.LastErrNo, "N02Dash", gErrhandler.LastErrMsg
End Function
Private Function ChangeDate(pDate As String) As String
Dim pDay As Long
Dim pMonth As Long
Dim pYear As Long
Dim Year_now As Long
   pYear = val(Left$(pDate, 4)) + 543
   pMonth = val(mID$(pDate, 6, 2))
   pDay = val(mID$(pDate, 9, 2))
   Select Case pMonth
      Case 10, 11, 12
         pYear = pYear + 1
         ChangeDate = "31/03/"
         ChangeDate = ChangeDate & Format$(Right$(pYear, 2), "00")
      Case 1, 2, 3
         ChangeDate = "31/03/"
         ChangeDate = ChangeDate & Format$(Right$(pYear, 2), "00")
      Case 4, 5, 6, 7, 8, 9
         ChangeDate = "30/09/"
         ChangeDate = ChangeDate & Format$(Right$(pYear, 2), "00")
   End Select
   '/*kam add 3/6/2547
   Year_now = val(year(Now)) + 543
   If ChangeDate = "30/09/" & Format$(Right$(Year_now, 2), "00") Then
      ChangeDate = Format$(pDay, "00") & "/" & Format$(pMonth, "00") & "/" & Format$(Right$(pYear, 2), "00")
   End If
   '*/
End Function


Private Sub Print_total()
On Error GoTo ErrHandle
Dim strPrint As String
Dim pcol() As Long
Dim mYY As Double
Dim tb As String
   tb = mVSP.TableBorder
   mVSP.TableBorder = tbNone
   mYY = mVSP.currentY
   Call DrawLineHorizonSpecial(mVSP, pcol, FRMT_DATA, 1, 10)
   strPrint = "|||||||รวม|" & Format(m_SumTotal(REMAIN_QTY), "#,##0") & "|" & Format(m_SumTotal(TOT_PRICE), "#,##0.00") & VSP_NEW_LINE
   Call mVSP.AddExportCol(" | |")
   Call mVSP.AddTable(FRMT_DATA, "", strPrint, pcol)
   Call DrawLineHorizonSpecial(mVSP, pcol, FRMT_DATA, 9, 10)
   Call DrawLineVerticalSpecial(mVSP, pcol, FRMT_DATA, 9, mVSP.currentY, mYY)
   Call DrawLineVerticalSpecial(mVSP, pcol, FRMT_DATA, 10, mVSP.currentY, mYY)
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mYY)
   mVSP.TableBorder = tb
   
   m_SumTotalAll(REMAIN_QTY) = m_SumTotalAll(REMAIN_QTY) + m_SumTotal(REMAIN_QTY)
   m_SumTotalAll(TOT_PRICE) = m_SumTotalAll(TOT_PRICE) + m_SumTotal(TOT_PRICE)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_total")
   Err.Raise gErrhandler.LastErrNo, "Print_total", gErrhandler.LastErrMsg
End Sub

Private Sub Print_TotalAll()
On Error GoTo ErrHandle
Dim strPrint As String
Dim pcol() As Long
Dim mYY As Double
Dim tb As String
   tb = mVSP.TableBorder
   mVSP.TableBorder = tbNone
   mYY = mVSP.currentY
   Call DrawLineHorizonSpecial(mVSP, pcol, FRMT_DATA, 1, 10)
   strPrint = "|||||||รวมทั้งหมด|" & Format_Number(m_SumTotalAll(REMAIN_QTY)) & "|" & Format_Number(m_SumTotalAll(TOT_PRICE)) & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_DATA, "", strPrint, pcol)
   Call DrawLineHorizonSpecial(mVSP, pcol, FRMT_DATA, 9, 10)
   Call DrawLineVerticalSpecial(mVSP, pcol, FRMT_DATA, 9, mVSP.currentY, mYY)
   Call DrawLineVerticalSpecial(mVSP, pcol, FRMT_DATA, 10, mVSP.currentY, mYY)
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mYY)
   mVSP.TableBorder = tb
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_total")
   Err.Raise gErrhandler.LastErrNo, "Print_total", gErrhandler.LastErrMsg
End Sub
