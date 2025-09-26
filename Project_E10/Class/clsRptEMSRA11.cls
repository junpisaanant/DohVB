VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSRA11"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const SCREEN_ID = "EMSRA11"
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String
Private mCol() As Long
Private curY As Long
Private Const MODULE_NAME As String = "clsRptEMSRA11"
Private Const FRMT_REPORT1 = "^100|" & VSP_NEW_LINE
Private Const FRMT_TABLE1 = "^4|^7|^5|^17|^22|^8|^9|^10|^8|^10" & VSP_NEW_LINE
Private Const FRMT_DATA = "^4|^7|^5|<17|<22|^8|^9|>10|>8|>10" & VSP_NEW_LINE

Private mAgrd As CgrdArray

Private m_CONDITION As String
Private m_ORG_CODE As String
Private m_ORG_NAME As String
Private m_ORG_CODE_FR As String
Private m_ORG_CODE_TO As String
Private m_BUDGET_YEAR As String
Private m_Prt_Org_Code As String
Private m_Prt_Org_Name As String
Private m_PAYMENT_PERIOD As String
Private m_OFFICE_MAT_TYPE_CODE_FR As String
Private m_OFFICE_MAT_TYPE_CODE_TO As String
Private m_SumTotal As Double
Private m_SumTotal_All As Double
Private m_SumQTY As Integer
Private m_SumQTY_All As Integer


Private blnLastRecord As Boolean

Private Enum COL_DATA
   ORG_ID = 0
   Org_Code
   Org_SubCode
   Org_Name
   Parent_Org_ID
   Parent_Org_Code
   Parent_Org_SubCode
   Parent_Org_Name
   OFFICE_MAT_MAKE_ID
   OFFICE_MAT_MAKE_CODE
   OFFICE_MAT_MAKE_NAME
   OFFICE_MAT_TYPE_ID
   OFFICE_MAT_TYPE_CODE
   OFFICE_MAT_TYPE_NAME
   OFFICE_MAT_ID
   OFFICE_MAT_CODE
   OFFICE_MAT_NAME
   LAST_REC_DATE
   UNIT_ID
   UNIT_CODE
   UNIT_SHORT_NAME
   UNIT_PRICE
   REMAIN_QTY
   COUNT_DATA
End Enum

Public Property Let P_CONDITION(pValue As String)
   m_CONDITION = pValue
End Property
Public Property Let P_ORG_CODE_FR(pValue As String)
   m_ORG_CODE_FR = pValue
End Property
Public Property Let P_ORG_CODE_TO(pValue As String)
   m_ORG_CODE_TO = pValue
End Property
Public Property Let P_BUDGET_YEAR(pValue As String)
   m_BUDGET_YEAR = pValue
End Property
Public Property Let P_PAYMENT_PERIOD(pValue As String)
   m_PAYMENT_PERIOD = pValue
End Property

Public Property Let P_OFFICE_MAT_TYPE_CODE_FR(pValue As String)
   m_OFFICE_MAT_TYPE_CODE_FR = pValue
End Property

Public Property Let P_OFFICE_MAT_TYPE_CODE_TO(pValue As String)
   m_OFFICE_MAT_TYPE_CODE_TO = pValue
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

   mVSP.ForceExportData = False
   
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิดล่าง
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา
   
   mVSP.ForceExportData = True
   
   mVSP.CancelPrintFile = mVSP.SaveFile And Not blnLastRecord
   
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

   mVSP.CancelPrintFile = mVSP.SaveFile And IIf(mVSP.CurrentPage > 1, True, False)

   Call PrintHeadReport
   Call PrintHeaderTable
   
   mVSP.CancelPrintFile = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_newpage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_newpage", gErrhandler.LastErrMsg
End Sub
Private Sub Class_Initialize()
On Error GoTo ErrHandle
   Set mAgrd = New CgrdArray
   Call mAgrd.init(COL_DATA.COUNT_DATA)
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

      .ForceExportData = False

      .StartTable
         Call .AddTable("<30|^40|>30" & VSP_NEW_LINE, "ศูนย์เครื่องจักรกล : [" & m_ORG_CODE & "] " & m_ORG_NAME & "|" & "สังกัด : [" & m_Prt_Org_Code & "] " & m_Prt_Org_Name & "|" & "วันที่ " & Format(GetServerUserDate(True), "DD/MM/YYYY"), tmpstr, pcol)
         Call .TableCell(10, tcFontSize, 1, 3)
         Call .TableCell(False, tcFontBold, 1, 3)
      .EndTable
       
      .ForceExportData = True
       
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
   Call mVSP.AddExportCol("ศูนย์|")
   Call mVSP.AddTable(FRMT_TABLE1, "", tmpstr, mCol())

   tmpstr = "ที่|ยี่ห้อ|พัสดุ|||ครั้งหลังสุด|||คงเหลือ|" & VSP_NEW_LINE
   Call mVSP.AddExportCol("เครื่องจักรกล|")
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

Private Function GetData(Optional ByRef lngErrCode As Long) As Boolean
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

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.Org_Center) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", m_ORG_CODE_FR) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", m_ORG_CODE_TO) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", m_BUDGET_YEAR) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "PAYMENT_PERIOD", m_PAYMENT_PERIOD) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "OFFICE_MAT_TYPE_CODE_FR", m_OFFICE_MAT_TYPE_CODE_FR) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "OFFICE_MAT_TYPE_CODE_TO", m_OFFICE_MAT_TYPE_CODE_TO) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "E10_RepEMSRA11", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, lngErrCode) Then GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   

   
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
      GetData = True
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      If val(sData) >= RET_INVALID_PRECONDITION Then
         sData = gSaSc.SASDGetValue(rcode, RET_MSG)
         pMsgThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
         Call GetResMsg(0, GetMsg(Load_Data_Fail, pMsgThai), sData, vbCritical, MSG_TITLE_CRITICAL)
      Else
         sData = gSaSc.SASDGetValue(rcode, RET_MSG)
         Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      End If
      GoTo BEFORE_EXIT
   End If
         
   RecordCount = val(gSaSc.SASDGetValue(rcode, row_count))
   If RecordCount > 0 Then
      ReDim pData(0 To COL_DATA.COUNT_DATA - 1)
   End If
   For i = 0 To RecordCount - 1
   
      Call GetData_Record_Array(gSaSc, rcode, pData, i)
      Call mAgrd.Add(pData)
   Next i
   GetData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Public Function ShowData(Optional ByRef pErrCode As Long) As Boolean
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
   If Not GetData(pErrCode) Then
      GoTo BEFORE_EXIT
   End If
   RecordCount = mAgrd.ItemCount
   If RecordCount > 0 Then
      m_ORG_CODE = mAgrd.data(1, COL_DATA.Org_Code)
      m_ORG_NAME = mAgrd.data(1, COL_DATA.Org_Name)
      m_Prt_Org_Code = mAgrd.data(1, COL_DATA.Parent_Org_Code)
      m_Prt_Org_Name = mAgrd.data(1, COL_DATA.Parent_Org_Name)
   End If
   
   m_SumTotal = 0
   m_SumTotal_All = 0
   
   mVSP.StartDoc
      blnLastRecord = False
      For i = 1 To RecordCount
         
         If m_ORG_CODE <> mAgrd.data(i, COL_DATA.Org_Code) Then
            Row_index = 0
            m_ORG_CODE = mAgrd.data(i, COL_DATA.Org_Code)
            m_ORG_NAME = mAgrd.data(i, COL_DATA.Org_Name)
            m_Prt_Org_Code = mAgrd.data(i, COL_DATA.Parent_Org_Code)
            m_Prt_Org_Name = mAgrd.data(i, COL_DATA.Parent_Org_Name)
            mVSP.NewPage
         End If
         
         Row_index = Row_index + 1
         tmpstr = aPipe(Row_index) & aPipe(mAgrd.data(i, COL_DATA.OFFICE_MAT_MAKE_CODE)) & aPipe(mAgrd.data(i, COL_DATA.OFFICE_MAT_TYPE_CODE))
         tmpstr = tmpstr & aPipe(mAgrd.data(i, COL_DATA.OFFICE_MAT_CODE)) & aPipe(mAgrd.data(i, COL_DATA.OFFICE_MAT_NAME))
         tmpstr = tmpstr & aPipe(ThaiDate(mAgrd.data(i, COL_DATA.LAST_REC_DATE))) & aPipe(mAgrd.data(i, COL_DATA.UNIT_SHORT_NAME))
         tmpstr = tmpstr & aPipe(mAgrd.data(i, COL_DATA.UNIT_PRICE), "#,##0.00") & aPipe(mAgrd.data(i, COL_DATA.REMAIN_QTY), "#,##0")
         pTotalPrice = val(mAgrd.data(i, COL_DATA.UNIT_PRICE)) * val(mAgrd.data(i, COL_DATA.REMAIN_QTY))
         tmpstr = tmpstr & Format_Money(CStr(pTotalPrice)) & VSP_NEW_LINE
         'Format$(pTotalPrice, "#,##0.00")
         Call mVSP.AddExportCol("[" & mAgrd.data(i, COL_DATA.Org_Code) & "] " & mAgrd.data(i, COL_DATA.Org_Name))
         Call mVSP.AddTable(FRMT_DATA, "", tmpstr, mCol())
         
         m_SumTotal = m_SumTotal + pTotalPrice
         m_SumQTY = m_SumQTY + val(mAgrd.data(i, COL_DATA.REMAIN_QTY))
                 
         If m_ORG_CODE <> mAgrd.data(i + 1, COL_DATA.Org_Code) Then
                mVSP.ForceExportData = False
                Call Print_Total
                mVSP.ForceExportData = True
                
                m_SumTotal_All = m_SumTotal_All + m_SumTotal
                m_SumQTY_All = m_SumQTY_All + m_SumQTY
                m_SumTotal = 0
                m_SumQTY = 0
         End If
      Next i
   
      Call Print_TotalAll
      
      blnLastRecord = True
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
   pMonth = val(Mid$(pDate, 6, 2))
   pDay = val(Mid$(pDate, 9, 2))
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


Private Sub Print_Total()
On Error GoTo ErrHandle
Dim strPrint As String
Dim pcol() As Long
Dim mYY As Double
Dim tb As String
   tb = mVSP.TableBorder
   mVSP.TableBorder = tbNone
   mYY = mVSP.currentY
   Call DrawLineHorizonSpecial(mVSP, pcol, FRMT_DATA, 1, 10)
   strPrint = "|||||||รวม|" & m_SumQTY & "|" & Format_Money(CStr(m_SumTotal)) & VSP_NEW_LINE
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

Private Sub Print_TotalAll()
On Error GoTo ErrHandle
Dim strPrint As String
Dim tmpprint As String
Dim pcol() As Long
Dim mYY As Double
Dim tb As String
   tb = mVSP.TableBorder
   mVSP.TableBorder = tbNone
   mYY = mVSP.currentY
   Call DrawLineHorizonSpecial(mVSP, pcol, FRMT_DATA, 1, 10)
   
   tmpprint = m_SumQTY_All & "|" & Format_Money(CStr(m_SumTotal_All)) & VSP_NEW_LINE
   strPrint = "|||||||รวมทั้งหมด|" & tmpprint
   
   mVSP.ForceExportData = False
   Call mVSP.AddTable(FRMT_DATA, "", strPrint, pcol)
   mVSP.ForceExportData = True
   
   tmpprint = "รวมทั้งหมด|||||||||" & tmpprint
   mVSP.ForcePrintData = False
   Call mVSP.AddTable("^0|" & FRMT_DATA, "", tmpprint, pcol)
   mVSP.ForcePrintData = True
   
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
