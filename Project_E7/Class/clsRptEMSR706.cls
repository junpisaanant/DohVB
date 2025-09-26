VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR706"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const SCREEN_ID = "EMSR706"
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String
Private mCol() As Long
Private curY As Double
Private Const MODULE_NAME As String = "clsRptEMSR706"
Private Const CONST_FORMAT_HEADER_LINE2 = ">25|^2|^4|<5|>47|>17" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_LINE4 = "<25|^2|^4|<47|>22" & VSP_NEW_LINE
Private Const FRMT_REPORT1 = ">25|^2|^4|<47|>22" & VSP_NEW_LINE
Private Const FRMT_REPORT2 = ">25|^2|^4|<5|<27|>30" & VSP_NEW_LINE
Private Const FRMT_TABLE1 = "^5|^19|^8|^8|^8|^16|^8|^20|^8" & VSP_NEW_LINE
Private Const FRMT_TABLE2 = "^5|^19|^8|^8|^8|^8|^8|^8|^10|^10|^8" & VSP_NEW_LINE
Private Const FRMT_GROUP = "<100" & VSP_NEW_LINE
Private Const FRMT_DATA = "^5|<19|<8|<8|>8|>8|>8|>8|>10|>10|^8" & VSP_NEW_LINE
Private Const FRMT_DATA_ADJ = "0.95|0.9|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95"
Private Const FRMT_ENDPAGE = "^40|^30|^30" & VSP_NEW_LINE

Private mAgrd As CGrdArray
Private Const CONST_ADJ_Y = 100
Private Const c_MB_Footer = 700
Private Const c_MB_Data = 700

Private m_Org_Name As String

Private m_REPORT_ORG_ID As String
Private m_BUDGET_YEAR As String
Private m_PAYMENT_PERIOD As String
Private m_PART_TYPE_ID As String

Private m_COMM1_NAME As String
Private m_COMM1_POS As String
Private m_COMM2_NAME As String
Private m_COMM2_POS As String
Private m_COMM3_NAME As String
Private m_COMM3_POS As String

Private Const C_Column = 28
Private Const Org_ID = 0
Private Const Org_Code = 1
Private Const Org_Name = 2
Private Const INV_ID = 3
Private Const PART_TYPE_ID = 4
Private Const PART_TYPE_CODE = 5
Private Const PART_TYPE_NAME = 6
Private Const PART_ID = 7
Private Const PART_CODE = 8
Private Const PART_NAME = 9
Private Const MAKE_ID = 10
Private Const make_code = 11
Private Const MAKE_NAME = 12
Private Const BAL_FORWARD = 13
Private Const IN_QTY = 14
Private Const OUT_QTY = 15
Private Const AVAILABLE_STOCK = 16
Private Const PRICE = 17
Private Const PART_SIZE = 18
Private Const UNIT_ID = 19
Private Const UNIT_CODE = 20
Private Const UNIT_SHORT_NAME = 21
Private Const COMM1_NAME = 22
Private Const COMM1_POS = 23
Private Const COMM2_NAME = 24
Private Const COMM2_POS = 25
Private Const COMM3_NAME = 26
Private Const COMM3_POS = 27
Public Property Let c_ORG_NAME(pValue As String)
   m_Org_Name = pValue
End Property

Public Property Let c_REPORT_ORG_ID(pValue As String)
   m_REPORT_ORG_ID = pValue
End Property
Public Property Let C_BUDGET_YEAR(pValue As String)
   m_BUDGET_YEAR = pValue
End Property
Public Property Let C_PAYMENT_PERIOD(pValue As String)
   m_PAYMENT_PERIOD = pValue
End Property
Public Property Let C_PART_TYPE_ID(pValue As String)
   m_PART_TYPE_ID = pValue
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

Public Property Let C_COMM1_NAME(pValue As String)
    m_COMM1_NAME = pValue
End Property

Public Property Let C_COMM1_POS(pValue As String)
    m_COMM1_POS = pValue
End Property

Public Property Let C_COMM2_NAME(pValue As String)
    m_COMM2_NAME = pValue
End Property

Public Property Let C_COMM2_POS(pValue As String)
    m_COMM2_POS = pValue
End Property

Public Property Let C_COMM3_NAME(pValue As String)
    m_COMM3_NAME = pValue
End Property

Public Property Let C_COMM3_POS(pValue As String)
    m_COMM3_POS = pValue
End Property

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim tmpstr As String
Dim tmpFormat As String
Dim tmpFormat2 As String
Dim tmpFormat3 As String
Dim tmpFormat3Adj As String

Dim fb As Boolean
Dim y1 As Long
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim mb As Long

Dim tableHeight As Double

With mVSP

   fb = .FontBold
   fz = .FontSize
   tb = .TableBorder
   mb = .MarginBottom
   
   If .SaveFile Then
     If Not .CancelPrintFile Then .CancelPrintFile = True
   End If
   
   .FontSize = 12
   .FontBold = False
   .MarginBottom = c_MB_Footer
   .TableBorder = tbNone

'   tmpstr = "||;"
'   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   
   mVSP.currentY = mVSP.PageHeightBeforeNewPage - CalEndPageHight
'   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิดล่าง
'   Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 1, curY, mVSP.currentY)
'   Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 2, curY, mVSP.currentY)
'   Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 3, curY, mVSP.currentY)
'   Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 4, curY, mVSP.currentY)
'   Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 5, curY, mVSP.currentY)
'   Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 6, curY, mVSP.currentY)
'   Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 7, curY, mVSP.currentY)
'   Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 8, curY, mVSP.currentY)
'   Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 9, curY, mVSP.currentY)
'   Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 10, curY, mVSP.currentY)
'   Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 11, curY, mVSP.currentY)
'   Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 12, curY, mVSP.currentY)
   
   Call .FreeLine    'Free line = 320
   tmpFormat = ">1|^18|<16|>1|^18|<16|>1|^18|<16" & VSP_NEW_LINE
'   tmpFormat2 = "^30|^30|^30" & VSP_NEW_LINE
   'tmpFormat2 = ">1|^25|<1|^3|>1|^25|<1|^3|>1|^25|<1|^3" & VSP_NEW_LINE
   tmpFormat2 = ">1|^30|<1|^3|>1|^30|<1|^3|>1|^30|<1|^3" & VSP_NEW_LINE
   tmpFormat3 = ">7|<22|<1|>7|<22|<1|>7|<22|<1" & VSP_NEW_LINE
   tmpFormat3Adj = "0|095|0|0|0.95|0|0|0.95|0"
   
   tmpstr = "||จนท.บัญชีพัสดุ|||หัวหน้าพัสดุ|||หัวหน้าหน่วยงาน" & VSP_NEW_LINE
   .CalcTable = VSP_CalTable(tmpFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & tmpstr
   tableHeight = tableHeight + .TextHei   'ความสูงของ Table
   
   Call .AddTable(tmpFormat, "", tmpstr, mCol(), , , , , , True)
   
   .penStyle = psDot
   y1 = mVSP.currentY
   .currentY = .currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, mCol(), tmpFormat, 2, 2)
   Call DrawLineHorizonSpecial(mVSP, mCol(), tmpFormat, 5, 5)
   Call DrawLineHorizonSpecial(mVSP, mCol(), tmpFormat, 8, 8)
   .currentY = y1
   .penStyle = psSolid
   
   tmpstr = ""
   If m_COMM1_NAME <> "" Then
      tmpstr = tmpstr & "(|" & m_COMM1_NAME & "|)||"
   Else
      tmpstr = tmpstr & "(||)||"
   End If
   If m_COMM2_NAME <> "" Then
      tmpstr = tmpstr & "(|" & m_COMM2_NAME & "|)||"
   Else
      tmpstr = tmpstr & "(||)||"
   End If
   If m_COMM3_NAME <> "" Then
      tmpstr = tmpstr & "(|" & m_COMM3_NAME & "|)|"
   Else
      tmpstr = tmpstr & "(||)|"
   End If
   tmpstr = tmpstr & VSP_NEW_LINE
'   tmpstr = "" & m_COMM1_NAME & "|" & m_COMM2_NAME & "|" & m_COMM3_NAME & VSP_NEW_LINE
'   .CalcTable = VSP_CalTable(tmpFormat2, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & tmpstr
'   tableHeight = tableHeight + .TextHei   'ความสูงของ Table
   Call .AddTable(tmpFormat2, "", tmpstr, mCol(), , , , , , True)

   tmpstr = "ตำแหน่ง|" & m_COMM1_POS & "||ตำแหน่ง|" & m_COMM2_POS & "||ตำแหน่ง|" & m_COMM3_POS & "|" & VSP_NEW_LINE
'   .CalcTable = VSP_CalTable(tmpFormat2, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & tmpstr
'   tableHeight = tableHeight + .TextHei   'ความสูงของ Table
   Call .AddTable(tmpFormat3, "", tmpstr, mCol(), , , , , , True, , , , tmpFormat3Adj)
'   Call .AddTable(tmpFormat3, "", tmpstr, mCol(), , , , , , True)

   .FontBold = fb
   .FontSize = fz
   .TableBorder = tb
   .MarginBottom = mb
   
   Call PrintFooter
   
   If .SaveFile Then
      If .CancelPrintFile Then .CancelPrintFile = False
   End If
   
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Function CalEndPageHight() As Double
On Error GoTo ErrHandle
Dim tmpstr As String
Dim tmpFormat As String
Dim tmpFormat2 As String
Dim tmpFormat3 As String
Dim tmpFormat3Adj As String
Dim fb As Boolean
Dim y1 As Long
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim mb As Long

Dim tableHeight As Double

With mVSP

   fb = .FontBold
   fz = .FontSize
   tb = .TableBorder
   
   .FontSize = 12
   .FontBold = False
   .TableBorder = tbNone

   'Free line = 320
  tableHeight = 320
'   'Safety
'   tableHeight = tableHeight + 100
   
   tmpFormat = ">1|^18|<16|>1|^18|<16|>1|^18|<16" & VSP_NEW_LINE
'   tmpFormat2 = "^30|^30|^30" & VSP_NEW_LINE
'   tmpFormat2 = ">1|^25|<1|^3|>1|^25|<1|^3|>1|^25|<1|^3" & VSP_NEW_LINE
   tmpFormat2 = ">1|^30|<1|^3|>1|^30|<1|^3|>1|^30|<1|^3" & VSP_NEW_LINE
   tmpFormat3 = ">7|<22|<1|>7|<22|<1|>7|<22|<1" & VSP_NEW_LINE
   tmpFormat3Adj = "0|095|0|0|0.95|0|0|0.95|0"
   
   tmpstr = "||จนท.บัญชีพัสดุ|||หัวหน้าพัสดุ|||หัวหน้าหน่วยงาน" & VSP_NEW_LINE
   .CalcTable = VSP_CalTable(tmpFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & tmpstr
   
   tableHeight = tableHeight + .TextHei
   'Call .AddTable(tmpFormat, "", tmpstr, mCol(), , , , , , True)
   
   tmpstr = ""
   If m_COMM1_NAME <> "" Then
      tmpstr = tmpstr & "(|" & m_COMM1_NAME & "|)||"
   Else
      tmpstr = tmpstr & "(||)||"
   End If
   If m_COMM2_NAME <> "" Then
      tmpstr = tmpstr & "(|" & m_COMM2_NAME & "|)||"
   Else
      tmpstr = tmpstr & "(||)||"
   End If
   If m_COMM3_NAME <> "" Then
      tmpstr = tmpstr & "(|" & m_COMM3_NAME & "|)|"
   Else
      tmpstr = tmpstr & "(||)|"
   End If
   tmpstr = tmpstr & VSP_NEW_LINE
'   tmpstr = "" & m_COMM1_NAME & "|" & m_COMM2_NAME & "|" & m_COMM3_NAME & VSP_NEW_LINE
   .CalcTable = VSP_CalTable(tmpFormat2, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & tmpstr
   tableHeight = tableHeight + .TextHei

   tmpstr = "ตำแหน่ง|" & m_COMM1_POS & "||ตำแหน่ง|" & m_COMM2_POS & "||ตำแหน่ง|" & m_COMM3_POS & "|" & VSP_NEW_LINE
   .CalcTable = VSP_CalTable(tmpFormat3, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & tmpstr
   Call CalTable(mVSP, mCol, tmpFormat3, tmpstr, tableHeight, tmpFormat3Adj)
'   tableHeight = tableHeight + .TextHei

   .FontBold = fb
   .FontSize = fz
   .TableBorder = tb
   
   End With
   
   CalEndPageHight = tableHeight
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Function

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
Dim pCol() As Long
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim mb As Long
Dim strprint  As String
   tb = mVSP.TableBorder
   fz = mVSP.FontSize
   fb = mVSP.FontBold
   mb = mVSP.MarginBottom
   mVSP.MarginBottom = c_MB_Footer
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
Dim fn As String
Dim tmpstr As String
Dim pBCurY As Long
Dim pECurY As Long
Dim pBCurX As Long
Dim pECurX As Long
Dim pLong As Long

   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   'fn = mVSP.FontName
   
   mVSP.TableBorder = tbNone
   mVSP.FontSize = 14
   mVSP.FontBold = True
   mVSP.FontName = G_FONTNAMETOP
   
   pBCurY = mVSP.currentY + 20
   mVSP.StartTable
   If m_PAYMENT_PERIOD = "12" Then
      tmpstr = "||/|1|พ. 2-04" & VSP_NEW_LINE
   ElseIf m_PAYMENT_PERIOD = "24" Then
      tmpstr = "|||1|พ. 2-04" & VSP_NEW_LINE
   End If
   Call mVSP.AddTable(FRMT_REPORT1, "", tmpstr, mCol(), , , , , False, True)
   Call mVSP.TableCell(12, tcFontSize, 1, 2, 1, 4)
   Call mVSP.TableCell(False, tcFontBold, 1, 5)
   Call mVSP.TableCell(12, tcFontSize, 1, 5)
   mVSP.EndTable
   pECurY = mVSP.currentY - 80
   pLong = pECurY - pBCurY
   pBCurX = mVSP.MarginLeft + mCol(1) + 50
   pECurX = mVSP.MarginLeft + mCol(2) - 50
   Call mVSP.DrawLine(pBCurX, pBCurY, pECurX, pBCurY) 'เส้นปิดบน
   Call mVSP.DrawLine(pBCurX, pECurY, pECurX, pECurY) 'เส้นปิดล่าง
   Call mVSP.DrawLine(pBCurX, pBCurY, pBCurX, pECurY) 'เส้นปิดซ้าย
   Call mVSP.DrawLine(pECurX, pBCurY, pECurX, pECurY) 'เส้นปิดขวา
   
   pBCurY = pECurY + 70
   mVSP.StartTable
   If m_PAYMENT_PERIOD = "12" Then
      tmpstr = "รายงานสรุปวัสดุประจำงวดที่|||2|ศูนย์เครื่องจักรกล: " & m_Org_Name & "|กรมทางหลวง" & VSP_NEW_LINE
   ElseIf m_PAYMENT_PERIOD = "24" Then
      tmpstr = "รายงานสรุปวัสดุประจำงวดที่||/|2|ศูนย์เครื่องจักรกล: " & m_Org_Name & "|กรมทางหลวง" & VSP_NEW_LINE
   End If
      
   Call mVSP.AddTable(">25|^2|^4|<5|>47|>17" & VSP_NEW_LINE, "", tmpstr, mCol(), , , , , False, True)
   Call mVSP.TableCell(12, tcFontSize, 1, 2, 1, 4)
   Call mVSP.TableCell(14, tcFontSize, 1, 5)
   Call mVSP.TableCell(False, tcFontBold, 1, 5, 1, 5)
   Call mVSP.TableCell(10, tcFontSize, 1, 6, 1, 6)
   mVSP.EndTable
   pECurY = pBCurY + pLong
   Call mVSP.DrawLine(pBCurX, pBCurY, pECurX, pBCurY) 'เส้นปิดบน
   Call mVSP.DrawLine(pBCurX, pECurY, pECurX, pECurY) 'เส้นปิดล่าง
   Call mVSP.DrawLine(pBCurX, pBCurY, pBCurX, pECurY) 'เส้นปิดซ้าย
   Call mVSP.DrawLine(pECurX, pBCurY, pECurX, pECurY) 'เส้นปิดขวา
   
   pBCurY = pECurY + 70
   mVSP.StartTable
   If m_PAYMENT_PERIOD = "12" Then
      tmpstr = "เมื่อวันที่||/|31 มีนาคม " & m_BUDGET_YEAR & "|เริ่มใช้ 1 ต.ค. 20" & VSP_NEW_LINE
   ElseIf m_PAYMENT_PERIOD = "24" Then
      tmpstr = "เมื่อวันที่|||31 มีนาคม " & m_BUDGET_YEAR & "|เริ่มใช้ 1 ต.ค. 20" & VSP_NEW_LINE
   End If
   Call mVSP.AddTable(FRMT_REPORT1, "", tmpstr, mCol(), , , , , False, True)
   Call mVSP.TableCell(12, tcFontSize, 1, 1, 1, 4)
   Call mVSP.TableCell(False, tcFontBold, 1, 5, 1, 5)
   Call mVSP.TableCell(10, tcFontSize, 1, 5, 1, 5)
   mVSP.EndTable
   pECurY = pBCurY + pLong
   Call mVSP.DrawLine(pBCurX, pBCurY, pECurX, pBCurY) 'เส้นปิดบน
   Call mVSP.DrawLine(pBCurX, pECurY, pECurX, pECurY) 'เส้นปิดล่าง
   Call mVSP.DrawLine(pBCurX, pBCurY, pBCurX, pECurY) 'เส้นปิดซ้าย
   Call mVSP.DrawLine(pECurX, pBCurY, pECurX, pECurY) 'เส้นปิดขวา
   
   pBCurY = pECurY + 70
   mVSP.StartTable
   If gCurrBudgetEquipType = "F" Then
      If m_PAYMENT_PERIOD = "12" Then
         tmpstr = "เงินทุนหมุนเวียน|||30 กันยายน " & m_BUDGET_YEAR & "|" & VSP_NEW_LINE
      ElseIf m_PAYMENT_PERIOD = "24" Then
         tmpstr = "เงินทุนหมุนเวียน||/|30 กันยายน " & m_BUDGET_YEAR & "|" & VSP_NEW_LINE
      End If
   ElseIf gCurrBudgetEquipType = "B" Then
      If m_PAYMENT_PERIOD = "12" Then
         tmpstr = "เงินงบประมาณ|||30 กันยายน " & m_BUDGET_YEAR & "|หน้าที่ " & mVSP.CurrentPage & VSP_NEW_LINE
      ElseIf m_PAYMENT_PERIOD = "24" Then
         tmpstr = "เงินงบประมาณ||/|30 กันยายน " & m_BUDGET_YEAR & "|หน้าที่ " & mVSP.CurrentPage & VSP_NEW_LINE
      End If
   End If
   
   Call mVSP.AddTable(CONST_FORMAT_HEADER_LINE4, "", tmpstr, mCol(), , , , , False, True)
   Call mVSP.TableCell(12, tcFontSize, 1, 1, 1, 4)
   Call mVSP.TableCell(False, tcFontBold, 1, 5, 1, 5)
   Call mVSP.TableCell(10, tcFontSize, 1, 5, 1, 5)
   mVSP.EndTable
   pECurY = pBCurY + pLong
   Call mVSP.DrawLine(pBCurX, pBCurY, pECurX, pBCurY) 'เส้นปิดบน
   Call mVSP.DrawLine(pBCurX, pECurY, pECurX, pECurY) 'เส้นปิดล่าง
   Call mVSP.DrawLine(pBCurX, pBCurY, pBCurX, pECurY) 'เส้นปิดซ้าย
   Call mVSP.DrawLine(pECurX, pBCurY, pECurX, pECurY) 'เส้นปิดขวา
   
   'mVSP.FontName = fn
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
'Dim fb As Boolean
'Dim fz As Long
'Dim tb As Long
'Dim pw As Long
'Dim tmpstr As String
'   fb = mVSP.FontBold
'   fz = mVSP.FontSize
'   tb = mVSP.TableBorder
'   mVSP.TableBorder = tbColumns
'   mVSP.FontSize = 12
'   mVSP.FontBold = False
'
'   curY = mVSP.currentY
'   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.PageWidth - mVSP.MarginRight, curY)  'เส้นปิดบน
'   tmpstr = "ลำ||||ยอดยก|จำนวน||ราคา|จำนวนนับ;"
'   Call mVSP.AddTable(FRMT_TABLE1, "", tmpstr, mCol(), , , , , , True)
'   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(4), mVSP.currentY, mVSP.MarginLeft + mCol(5), mVSP.currentY) 'เส้นปิดบน
'   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(6), mVSP.currentY, mVSP.MarginLeft + mCol(7), mVSP.currentY) 'เส้นปิดบน
'
'   tmpstr = "ดับ|ประเภทและชื่อวัสดุ|ขนาด|หน่วย|มาจาก|รับ|จ่าย|ยอด|ต่อหน่วย|รวม|-ขาด;"
'   Call mVSP.AddTable(FRMT_TABLE2, "", tmpstr, mCol(), , , , , False, True)
'   tmpstr = "ที่||||งวดก่อน|ในงวดนี้|ในงวดนี้|คงเหลือ|||+เกิน;"
'   Call mVSP.AddTable(FRMT_TABLE2, "", tmpstr, mCol(), , , , , False, True)
'   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิดล่าง
'   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
'   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา
'   curY = mVSP.currentY
'
'   mVSP.FontBold = fb
'   mVSP.FontSize = fz
'   mVSP.TableBorder = tb
'
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim strprint As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbAll
      .FontSize = 12
      .FontBold = False
   
      .StartTable
         
         strprint = "ลำ" & vbCrLf & "ดับ" & vbCrLf & "ที่|ประเภทและชื่อวัสดุ|ขนาด|หน่วย|ยอดยกมาจากงวดก่อน|จำนวน||ยอดคงเหลือ|ราคา||จำนวนนับ" & vbCrLf & "-ขาด" & vbCrLf & "+เกิน" & VSP_NEW_LINE
         Call .AddTable(FRMT_TABLE2, "", strprint, mCol(), , , , , , True)
                           
         strprint = "|ประเภทและชื่อวัสดุ|ขนาด|หน่วย||รับในงวดนี้|จ่ายในงวดนี้|ยอด|ต่อหน่วย|รวม|นับ" & VSP_NEW_LINE
         Call .AddTable(FRMT_TABLE2, "", strprint, mCol(), , , , , False, True)
         
         strprint = "||||||||||" & VSP_NEW_LINE
         Call .AddTable(FRMT_TABLE2, "", strprint, mCol(), , , , , False, True)
                  
         ' Setting Row 1
         Call .TableCell(3, tcRowSpan, 1, 1, 3, 1)
         Call .TableCell(3, tcRowSpan, 1, 2, 3, 2)
         Call .TableCell(3, tcRowSpan, 1, 3, 3, 3)
         Call .TableCell(3, tcRowSpan, 1, 4, 3, 4)
         Call .TableCell(3, tcRowSpan, 1, 5, 3, 5)
         Call .TableCell(3, tcRowSpan, 1, 8, 3, 8)
         Call .TableCell(3, tcRowSpan, 1, 11, 3, 11)
         
         Call .TableCell(2, tcColSpan, 1, 6, 1, 7)
         Call .TableCell(2, tcColSpan, 1, 9, 1, 10)
         
         Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 1, 11)
         
         'Setting Row 2
         Call .TableCell(2, tcRowSpan, 2, 6, 3, 6)
         Call .TableCell(2, tcRowSpan, 2, 7, 3, 7)
         Call .TableCell(2, tcRowSpan, 2, 9, 3, 9)
         Call .TableCell(2, tcRowSpan, 2, 10, 3, 10)
         
         Call .TableCell(taCenterMiddle, tcAlign, 2, 1, 2, 11)
      
      .EndTable
      
      curY = .currentY
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   
   End With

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
Dim pCol() As Long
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
   If Not SASDAddVar(gSASc, pSASD, "REPORT_ORG_ID", m_REPORT_ORG_ID) Then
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
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_ID", m_PART_TYPE_ID) Then
      GoTo BEFORE_EXIT
   End If
   
'   rcode = gSASc.CallService("E7_RepEMSR706", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call MsgBox("SASD Call Service Error : " & gSASc.GetLastError)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E7_RepEMSR706", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
'      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)

      m_COMM1_NAME = SASDGetValue(gSASc, rcode, "REPORTER_NAME")
      m_COMM1_POS = SASDGetValue(gSASc, rcode, "REPORTER_POS")
      m_COMM2_NAME = SASDGetValue(gSASc, rcode, "AUDITOR_NAME")
      m_COMM2_POS = SASDGetValue(gSASc, rcode, "AUDITOR_POS")
      m_COMM3_NAME = SASDGetValue(gSASc, rcode, "HEAD_OFF_NAME")
      m_COMM3_POS = SASDGetValue(gSASc, rcode, "HEAD_OFF_POS")
      
      GetData = True
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      If val(sData) >= RET_INVALID_PRECONDITION Then
         sData = gSASc.SASDGetValue(rcode, RET_MSG)
         pMsgThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
         Call GetResMsg(0, GetMsg(Load_Data_Fail, pMsgThai), sData, vbCritical, MSG_TITLE_CRITICAL)
      Else
         sData = gSASc.SASDGetValue(rcode, RET_MSG)
         Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      End If
'      sData = gSASc.SASDGetValue(rcode, RET_MSG)
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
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
Dim NowTypeId As Long
Dim NextTypeId As Long
Dim tmpstr As String
Dim i As Long
Dim seq As Long
Dim endPageHeight  As Double

   mVSP.MarginLeft = 600
   mVSP.MarginRight = 600
   mVSP.MarginBottom = c_MB_Data
   mVSP.MarginTop = 600
   mVSP.FontSize = 12
   mVSP.TableBorder = tbAll
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
   RecordCount = mAgrd.ItemCount
'   If RecordCount < 1 Then
'      Call MsgBox("ไม่พบข้อมูลตามเงื่อนไขที่ระบุ")
'      GoTo BEFORE_EXIT
'   End If
   mVSP.StartDoc
   For i = 1 To RecordCount
'         If i Mod 8 = 0 Then
'            mVSP.NewPage
'         End If
      NowTypeId = mAgrd.Data(i, PART_TYPE_CODE)
      If NextTypeId <> NowTypeId Then
         tmpstr = aPipe(mAgrd.Data(i, PART_TYPE_NAME)) & VSP_NEW_LINE
         mVSP.FontBold = True
         
         Dim groupHeight As Double
         mVSP.CalcTable = VSP_CalTable(FRMT_GROUP, mVSP.PageWidth - mVSP.MarginLeft - mVSP.MarginRight, mCol, VSP_NEW_LINE) & tmpstr
         groupHeight = mVSP.TextHei
         endPageHeight = CalEndPageHight()
         If mVSP.currentY + groupHeight > mVSP.PageHeightBeforeNewPage - endPageHeight Then
            mVSP.NewPage
         End If
         Call mVSP.AddTable(FRMT_GROUP, "", tmpstr, mCol(), , , , , , True)
         mVSP.FontBold = False
         NextTypeId = NowTypeId
         seq = 0
      End If
      
'      If mAgrd.data(i, COMM1_NAME) <> "" Then
'         m_COMM1_NAME = ""
'         m_COMM1_NAME = mAgrd.data(i, COMM1_NAME)
'         m_COMM1_NAME = "( " & m_COMM1_NAME & " )"
'         m_COMM1_POS = "ตำแหน่ง " & mAgrd.data(i, COMM1_POS)
'      End If
'      If mAgrd.data(i, COMM2_NAME) <> "" Then
'         m_COMM2_NAME = ""
'         m_COMM2_NAME = mAgrd.data(i, COMM2_NAME)
'         m_COMM2_NAME = "( " & m_COMM2_NAME & " )"
'         m_COMM2_POS = "ตำแหน่ง " & mAgrd.data(i, COMM2_POS)
'      End If
'      If mAgrd.data(i, COMM3_NAME) <> "" Then
'         m_COMM3_NAME = ""
'         m_COMM3_NAME = mAgrd.data(i, COMM3_NAME)
'         m_COMM3_NAME = "( " & m_COMM3_NAME & " )"
'         m_COMM3_POS = "ตำแหน่ง " & mAgrd.data(i, COMM3_POS)
'      End If
      If m_COMM1_NAME = "" Then
         m_COMM1_NAME = mAgrd(i, COMM1_NAME)
         m_COMM1_POS = mAgrd(i, COMM1_POS)
      End If
      If m_COMM2_NAME = "" Then
         m_COMM2_NAME = mAgrd(i, COMM2_NAME)
         m_COMM2_POS = mAgrd(i, COMM2_POS)
      End If
      If m_COMM3_NAME = "" Then
         m_COMM3_NAME = mAgrd(i, COMM3_NAME)
         m_COMM3_POS = mAgrd(i, COMM3_POS)
      End If

      seq = seq + 1
      tmpstr = aPipe(seq) & aPipe(mAgrd.Data(i, PART_NAME)) & aPipe(mAgrd.Data(i, PART_SIZE))
      tmpstr = tmpstr & aPipe(mAgrd.Data(i, UNIT_SHORT_NAME)) & aPipe(mAgrd.Data(i, BAL_FORWARD))
      tmpstr = tmpstr & aPipe(mAgrd.Data(i, IN_QTY), "#,##0") & aPipe(mAgrd.Data(i, OUT_QTY), "#,##0")
      tmpstr = tmpstr & aPipe(mAgrd.Data(i, AVAILABLE_STOCK))
      tmpstr = tmpstr & aPipe(Format(mAgrd.Data(i, PRICE), "#,##0.00"))
      tmpstr = tmpstr & aPipe(Format(val(mAgrd.Data(i, AVAILABLE_STOCK)) * val(mAgrd.Data(i, PRICE)), "#,##0.00")) & VSP_NEW_LINE
      
      
      endPageHeight = CalEndPageHight()
      
      Dim tableHeight As Double
      mVSP.CalcTable = VSP_CalTable(FRMT_DATA, mVSP.PageWidth - mVSP.MarginLeft - mVSP.MarginRight, mCol, VSP_NEW_LINE) & tmpstr
      tableHeight = mVSP.TextHei
      
      If mVSP.currentY + tableHeight > mVSP.PageHeightBeforeNewPage - endPageHeight Then
         mVSP.NewPage
      End If
      
      Call mVSP.AddTable(FRMT_DATA, "", tmpstr, mCol(), , , , , , True, , , , FRMT_DATA_ADJ)
      curY = mVSP.currentY
   Next i
   
   mVSP.EndDoc
   
   Call PrintOverlayPageNo(mVSP, , 1700)  'Only for EMSR706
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


