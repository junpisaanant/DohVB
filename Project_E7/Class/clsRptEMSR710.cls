VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR710"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const SCREEN_ID = "EMSR710"
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String
Private mCol() As Long
Private curY As Long
Private Const MODULE_NAME As String = "clsRptEMSR710"
Private Const FRMT_REPORT1 = "^100|" & VSP_NEW_LINE
Private Const FRMT_TABLE1 = "^35|^40|^25" & VSP_NEW_LINE
Private Const FRMT_DATA = "<!35|<40|>!25" & VSP_NEW_LINE
Private Const FRMT_TOTAL = "<!35|>40|>!25" & VSP_NEW_LINE
Private mAgrd As CGrdArray
Private mLastY As Double
Private pTotalAll As Double
Private pTotalDetail As Double
Private m_BUDGET_YEAR As String
Private m_BUDGET_TYPE As String
Private m_ORG_FULLADDRESS_FROM As String
Private m_ORG_FULLADDRESS_TO As String
Private m_ORG_FULLCODE_FROM As String
Private m_ORG_FULLCODE_TO As String

Private m_TYPE_Code As String
Private m_TYPE_Name As String

Private m_PRINT_ORG As Boolean

Private m_TypeName() As String
Private m_TotalPrice() As String
Private m_SumTotal As Long

Private Const C_Column = 4
Private Const cOrg_FullCode = 0
Private Const cOrg_Name = 1
Private Const cPART_TYPE_NAME = 2
Private Const cPRICE = 3

Public Property Let BUDGET_YEAR(pValue As String)
   m_BUDGET_YEAR = pValue
End Property

Public Property Let BUDGET_TYPE(pValue As String)
   m_BUDGET_TYPE = pValue
End Property

Public Property Let ORG_FULLADDRESS_FROM(pValue As String)
   m_ORG_FULLADDRESS_FROM = pValue
End Property

Public Property Let ORG_FULLADDRESS_TO(pValue As String)
   m_ORG_FULLADDRESS_TO = pValue
End Property

Public Property Let ORG_FULLCODE_FROM(pValue As String)
   m_ORG_FULLCODE_FROM = pValue
End Property

Public Property Let ORG_FULLCODE_TO(pValue As String)
   m_ORG_FULLCODE_TO = pValue
End Property

Public Property Let PRINT_ORG(pValue As Boolean)
   m_PRINT_ORG = pValue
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
'   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิดล่าง
'   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
'   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา
   If mVSP.SaveFile Then
     If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If
   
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
Dim strprint  As String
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
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.FontName = G_FONTNAMETOP
   With mVSP
'      .FontSize = 16
'      .FontBold = True
'      .TextAlign = taCenterTop
'      .Text = "รายงานสรุปราคาพัสดุคงเหลือตามประเภทพัสดุ"



      tmpstr = ""
      If m_ORG_FULLADDRESS_FROM <> "" Then
         tmpstr = "เงื่อนไข ศูนย์เครื่องจักรกล จาก " & m_ORG_FULLADDRESS_FROM & "   ถึง " & m_ORG_FULLADDRESS_TO
      End If
      'Call .AddTable(">10|^80|>10;", "", "|รายงานสรุปใบสั่งจ่ายน้ำมัน|;", pCOl)
      Call PrintHeaderGlobal(mVSP, "รายงานสรุปราคาพัสดุคงเหลือตามประเภทพัสดุ", "", "", 14, , , , , tmpstr)

'
'      .FreeLine
'
'      .FontSize = 14
'      .FontBold = True
'      .TextAlign = taLeftTop
'      If gCurrBudgetEquipType = "F" Then
'         .Text = "เงินทุนหมุนเวียน"
'      ElseIf gCurrBudgetEquipType = "B" Then
'         .Text = "เงินงบประมาณ"
'      End If
'
'      .FontSize = 14
'      .FontBold = True
'      .TextAlign = taCenterTop
'      .Text = "ประจำปีงบประมาณ " & m_BUDGET_YEAR
'
'      .FontSize = 12
'      .FontBold = False
'      .TextAlign = taRightTop
'      .Text = " "
'
'      .FontSize = 12
'      .FontBold = False
'      .TextAlign = taLeftTop
'      .Text = vbCrLf & "เงื่อนไข ศูนย์เครื่องจักรกล จาก " & m_ORG_FULLADDRESS_FROM & " ถึง " & m_ORG_FULLADDRESS_TO
'
'      .FontSize = 12
'      .FontBold = False
'      .TextAlign = taRightTop
'      .Text = "วันที่พิมพ์ " & Format(GetServerUserDate(True), "DD/MM/YYYY")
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
   mVSP.FontSize = 12
   mVSP.FontBold = False
   
   curY = mVSP.currentY
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.PageWidth - mVSP.MarginRight, curY)  'เส้นปิดบน
   tmpstr = "ศูนย์เครื่องจักรกล|ชื่อประเภทพัสดุ|ราคา" & VSP_NEW_LINE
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
Dim strprint As String
Dim pcol() As Long
Dim pMsgThai As String
   GetData = False

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", m_BUDGET_YEAR) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_FROM", m_ORG_FULLCODE_FROM) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_TO", m_ORG_FULLCODE_TO) Then
      GoTo BEFORE_EXIT
   End If
   

   If Not CallService(gSASc, "E7_RepEMSR710", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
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
   
   RecordCount = val(gSASc.SASDGetValue(rcode, ROW_COUNT))
   If RecordCount > 0 Then
      ReDim pData(0 To C_Column - 1)
   End If
   For i = 0 To RecordCount - 1
      Call GetData_Record_Array(gSASc, rcode, pData, i)
      Call mAgrd.Add(pData)
   Next i
   
   sData = gSASc.SASDGetValue(rcode, "SUMROW_COUNT")
   m_SumTotal = val(sData)
   ReDim m_TypeName(m_SumTotal) As String
   ReDim m_TotalPrice(m_SumTotal) As String
   For i = 0 To m_SumTotal - 1
      m_TypeName(i) = SASDGetValue_Array(gSASc, rcode, "PART_TYPE_NAME", i)
      m_TotalPrice(i) = SASDGetValue_Array(gSASc, rcode, "PRICE", i)
   Next
   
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
Dim seq As Long
Dim NowTypeId As String
Dim NextTypeId As String
Dim sumHei As Double
Dim txtHei As Double

   mVSP.Orientation = orPortrait
   mVSP.MarginLeft = 600
   mVSP.MarginRight = 600
   mVSP.MarginBottom = 600
   mVSP.MarginTop = 600
   mVSP.FontSize = 12
   mVSP.TableBorder = tbNone
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
'   ReDim m_sumTotal(REMAIN_QTY To TOT_PRICE) As Double
   
   RecordCount = mAgrd.ItemCount
   If RecordCount > 0 Then
      m_TYPE_Code = mAgrd.data(1, cOrg_FullCode)
      m_TYPE_Name = mAgrd.data(1, cOrg_Name)
      NextTypeId = mAgrd.data(1, cOrg_FullCode)
   End If
   
   mVSP.StartDoc
   
   sumHei = CalTextHeight(FRMT_DATA, "||" & VSP_NEW_LINE)
   pTotalAll = 0
   
      For i = 1 To RecordCount
         NowTypeId = mAgrd.data(i, cOrg_FullCode)
         If NextTypeId <> NowTypeId Then
            If m_PRINT_ORG Then Call Print_total
            
            m_TYPE_Code = mAgrd.data(i, cOrg_FullCode)
            m_TYPE_Name = mAgrd.data(i, cOrg_Name)
            NextTypeId = NowTypeId
            
            pTotalAll = pTotalAll + pTotalDetail
            pTotalDetail = 0
            
            'mVSP.NewPage
         Else
            m_TYPE_Name = ""
         End If
         
         If i = 1 Then
            m_TYPE_Name = mAgrd.data(i, cOrg_Name)
         End If
         
         mVSP.FontSize = 12
         mVSP.TableBorder = tbNone
         mVSP.FontBold = False
         
         mLastY = mVSP.currentY
         tmpstr = aPipe(m_TYPE_Name) & aPipe(mAgrd.data(i, cPART_TYPE_NAME)) & aPipe(Format_Number(mAgrd.data(i, cPRICE), 2, True)) & VSP_NEW_LINE
         pTotalDetail = pTotalDetail + val(mAgrd.data(i, cPRICE))
         
         txtHei = CalTextHeight(FRMT_DATA, tmpstr)
         
         If mVSP.currentY + txtHei > mVSP.PageHeightBeforeNewPage Then
            Call DrawLineHorizonSpecial(mVSP, mCol, FRMT_DATA, 1, 1)
            mVSP.NewPage
            mLastY = mVSP.currentY
         End If
         
         If NextTypeId <> mAgrd.data(i + 1, cOrg_FullCode) Then
            If mVSP.currentY + txtHei + sumHei > mVSP.PageHeightBeforeNewPage Then
                Call DrawLineHorizonSpecial(mVSP, mCol, FRMT_DATA, 1, 1)
                mVSP.NewPage
                mLastY = mVSP.currentY
            End If
         End If
            
         If m_PRINT_ORG Then
            Call mVSP.AddTable(FRMT_DATA, "", tmpstr, mCol())
            Call DrawLineHorizonSpecial(mVSP, mCol, FRMT_DATA, 2, 3)
            Call mVSP.DrawLine(mVSP.MarginLeft, mLastY, mVSP.MarginLeft, mVSP.currentY)
         End If
         
'         redim preser m_TYPE_Name
      Next i
   If RecordCount > 0 Then
      If m_PRINT_ORG Then
        Call Print_total
        mVSP.NewPage
      End If
      Call Print_LastTotal
   End If
   
   mVSP.EndDoc
      Call PrintOverlayPageNo(mVSP, , 0)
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

Private Sub Print_total()
On Error GoTo ErrHandle
Dim strprint As String
Dim pcol() As Long
Dim mYY As Double
Dim tb As String
Dim strFormat As String
   tb = mVSP.TableBorder
   mVSP.TableBorder = tbNone
   mYY = mVSP.currentY
   
   mVSP.FontSize = 12
   mVSP.TableBorder = tbNone
   mVSP.FontBold = True
   
   mLastY = mVSP.currentY
   mVSP.PenWidth = 15
   Call DrawLineHorizonSpecial(mVSP, pcol, FRMT_TOTAL, 1, 3)
   mVSP.PenWidth = 1
   strprint = "|รวม |" & Format(pTotalDetail, "#,##0.00") & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_TOTAL, "", strprint, pcol)
   mVSP.PenWidth = 15
   Call DrawLineHorizonSpecial(mVSP, pcol, FRMT_TOTAL, 1, 3)
   mVSP.PenWidth = 1
   Call mVSP.DrawLine(mVSP.MarginLeft, mLastY, mVSP.MarginLeft, mVSP.currentY)
   mVSP.TableBorder = tb
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_total")
   Err.Raise gErrhandler.LastErrNo, "Print_total", gErrhandler.LastErrMsg
End Sub

Private Sub Print_LastTotal()
On Error GoTo ErrHandle
Dim strprint As String
Dim pcol() As Long
Dim mYY As Double
Dim i As Long
Dim tb As String
Dim strFormat As String
Dim txtHei As Double
Dim sumHei As Double
Dim txtSum As Double

   tb = mVSP.TableBorder
   mVSP.TableBorder = tbNone
   mYY = mVSP.currentY
   
   mVSP.FontSize = 12
   mVSP.TableBorder = False
   mVSP.FontBold = True
   
   sumHei = CalTextHeight(FRMT_TOTAL, "||" & VSP_NEW_LINE)
   pTotalDetail = 0
   
   For i = 0 To m_SumTotal - 1
      mLastY = mVSP.currentY
      strprint = "|" & m_TypeName(i) & "|" & Format_Number(m_TotalPrice(i), 2, True) & VSP_NEW_LINE
      pTotalDetail = pTotalDetail + m_TotalPrice(i)
      
      txtHei = CalTextHeight(FRMT_TOTAL, strprint)
      txtSum = 0
      
      If i = m_SumTotal - 1 Then
        txtSum = sumHei
      End If
      
      If mVSP.currentY + txtHei + txtSum > mVSP.PageHeightBeforeNewPage Then
        Call DrawLineHorizonSpecial(mVSP, pcol, FRMT_DATA, 1, 1)
        mVSP.NewPage
        mLastY = mVSP.currentY
      End If
      
      Call mVSP.AddTable(FRMT_DATA, "", strprint, pcol)
      Call DrawLineHorizonSpecial(mVSP, pcol, FRMT_DATA, 2, 3)
      Call mVSP.DrawLine(mVSP.MarginLeft, mLastY, mVSP.MarginLeft, mVSP.currentY)
   Next
   
   mVSP.FontSize = 12
   mVSP.TableBorder = tbNone
   mVSP.FontBold = True
   
   mLastY = mVSP.currentY
   mVSP.PenWidth = 15
   Call DrawLineHorizonSpecial(mVSP, pcol, FRMT_TOTAL, 1, 3)
   mVSP.PenWidth = 1
   strprint = "|รวมทั้งหมด |" & Format_Number(pTotalDetail, 2, True) & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_TOTAL, "", strprint, pcol)
   mVSP.PenWidth = 15
   Call DrawLineHorizonSpecial(mVSP, pcol, FRMT_TOTAL, 1, 3)
   mVSP.PenWidth = 1
   Call mVSP.DrawLine(mVSP.MarginLeft, mLastY, mVSP.MarginLeft, mVSP.currentY)
   
   mVSP.TableBorder = tb
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_total")
   Err.Raise gErrhandler.LastErrNo, "Print_total", gErrhandler.LastErrMsg
End Sub

Private Function CalTextHeight(ByVal textFormat As String, ByVal textCal As String) As Double
    Dim pcol() As Long
    mVSP.CalcTable = VSP_CalTable(textFormat, mVSP.PageWidth - mVSP.MarginLeft - mVSP.MarginRight, pcol(), VSP_NEW_LINE) & textCal
    CalTextHeight = mVSP.TextHei
End Function
