VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSRA08"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const SCREEN_ID As String = "EMSRA08"
Private Const MODULE_NAME As String = "clsRptEMSRA08"
Attribute MODULE_NAME.VB_VarHelpID = -1

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String

Private mCol() As Long
Private curY As Long

Private Const CONST_FORMAT_HEADER_LINE2 As String = ">25|^2|^4|<5|>47|>17;"
Private Const CONST_FORMAT_HEADER_LINE4 As String = "<25|^2|^4|<47|>22;"
Private Const FRMT_REPORT1 As String = ">25|^2|^4|<47|>22;"
Private Const FRMT_REPORT2 As String = ">25|^2|^4|<5|<27|>30;"
Private Const FRMT_TABLE1 As String = "^5|^15|^7|^9|^9|^18|^9|^20|^8;"
Private Const FRMT_TABLE2 As String = "^5|^15|^7|^9|^9|^9|^9|^9|^10|^11|^7;"
Private Const FRMT_GROUP As String = "<100;"
Private Const FRMT_DATA As String = "^5|<15|<7|<9|>9|>9|>9|>9|>10|>11|^7;"
Private Const FRMT_ENDPAGE As String = "^40|^30|^30;"

Private mCArray As CgrdArray

Private Const CONST_ADJ_Y As Double = 100
Private Const c_MB_Footer As Double = 700
Private Const c_MB_Data As Double = 1800

Private mOrgId As String
Private mOrgName As String
Private mReportOrgID As String
Private mBudgetYear As String
Private mPaymentPeriod As String
Private mOfficeMatTypeID As String

Private mReporterName As String
Private mReporterPos As String

Private mAuditorName As String
Private mAuditorPos As String

Private mHeadOffName As String
Private mHeadOffPos As String

Private Enum TCOL
   C_OFFICE_MAT_TYPE_ID = 0
   C_OFFICE_MAT_TYPE_CODE
   C_OFFICE_MAT_TYPE_NAME
   C_OFFICE_MAT_ID
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_OFFICE_MAT_SIZE
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME
   C_BAL_FORWARD
   C_REC_QTY
   C_PAY_QTY
   C_REMAIN_QTY
   C_UNIT_PRICE
   C_TOT_PRICE
   C_BAL_FORWARD_S
   C_REC_QTY_S
   C_PAY_QTY_S
   C_REMAIN_QTY_S
   C_COUNT
End Enum

Public Property Let P_ORG_ID(pValue As String)
   mOrgId = pValue
End Property

Public Property Let P_ORG_NAME(pValue As String)
   mOrgName = pValue
End Property

Public Property Let P_REPORT_ORG_ID(pValue As String)
   mReportOrgID = pValue
End Property

Public Property Let P_BUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
End Property

Public Property Let P_PAYMENT_PERIOD(pValue As String)
   mPaymentPeriod = pValue
End Property

Public Property Let P_OFFICE_MAT_TYPE_ID(pValue As String)
   mOfficeMatTypeID = pValue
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

Private Sub PrintCommitee()
On Error GoTo ErrHandle
   
Dim sPrint As String
Dim sFormat As String

Dim fb As Boolean
Dim y1 As Long
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim mb As Long

Dim dTempCY As Double

Dim ps As PenStyleSettings

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      mb = .MarginBottom
      ps = .penStyle
      
      If .SaveFile Then
        If Not .CancelPrintFile Then .CancelPrintFile = True
      End If
      
      .FontSize = 12
      .FontBold = False
      .MarginBottom = G_MARGINBOTTOM
      .TableBorder = tbNone
   
      Call .FreeLine
      
      sPrint = "||จนท.บัญชีพัสดุ|||หัวหน้าพัสดุ|||หัวหน้าหน่วยงาน;"
      sFormat = ">1|^18|<16|>1|^18|<16|>1|^18|<16;"
      Call .AddTable(sFormat, "", sPrint, mCol(), , , , , , True)
      
      dTempCY = .currentY
      .currentY = .currentY - CONST_ADJ_Y
      
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mVSP, mCol(), sFormat, 2, 2)
      Call DrawLineHorizonSpecial(mVSP, mCol(), sFormat, 5, 5)
      Call DrawLineHorizonSpecial(mVSP, mCol(), sFormat, 8, 8)
      .penStyle = psSolid
      
      .currentY = dTempCY
      
      sPrint = "|" & IIf(mReporterName = "", "|" & mReporterName & "|", "|( " & mReporterName & " )|") & _
               "||" & IIf(mAuditorName = "", "|" & mAuditorName & "|", "|( " & mAuditorName & " )|") & _
               "||" & IIf(mHeadOffName = "", "|" & mHeadOffName & "|", "|( " & mHeadOffName & " )|") & _
               "|;"
      
      sFormat = " ^21|>4|^300|<6|^38|>6|^300|<6|^38|>6|^300|<4|^21;"
      Call .AddTable(sFormat, "", sPrint, mCol(), , , , , , True)
      
      sFormat = "^30|^30|^30;"
      sPrint = " " & IIf(mReporterPos = "", "", "ตำแหน่ง " & mReporterPos) & _
               "|" & IIf(mAuditorPos = "", "", "ตำแหน่ง " & mAuditorPos) & _
               "|" & IIf(mHeadOffPos = "", "", "ตำแหน่ง " & mHeadOffPos) & _
               ";"
               
      Call .AddTable(sFormat, "", sPrint, mCol(), , , , , , True)

      .penStyle = ps
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
      .MarginBottom = mb
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCommitee")
   Err.Raise gErrhandler.LastErrNo, "PrintCommitee", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim sPrint As String
Dim sFormat As String

   With mVSP
      
      Call PrintCommitee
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

   Set mCArray = New CgrdArray
   Call mCArray.init(TCOL.C_COUNT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Set mCArray = Nothing
   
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
Dim strPrint  As String

   With mVSP

      tb = .TableBorder
      fz = .FontSize
      fb = .FontBold
      mb = .MarginBottom
   
      .MarginBottom = c_MB_Footer
      .FontName = G_FONTNAMEBOTTOM
      .FontSize = G_FONTSIZEBOTTOM
      .FontBold = G_FONTBOLDBOTTOM
   
      yy = .currentY
      XX = .currentX
   
      .currentX = .MarginLeft
      .currentY = .PageHeight - .MarginBottom + 100
      .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
      .TextAlign = taLeftMiddle
      .Text = "รหัสรายงาน : " & SCREEN_ID
      .TextAlign = taCenterMiddle
      .Text = "กรมทางหลวง"
      .TextAlign = taRightMiddle
      .Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
      .currentX = XX
      .currentY = yy
      
      .MarginBottom = mb
      .TableBorder = tb
      .FontSize = fz
      .FontBold = fb

   End With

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
Dim pBCurY As Long
Dim pECurY As Long
Dim pBCurX As Long
Dim pECurX As Long
Dim pLong As Long

Dim tmpCurrentY As Double

Dim strPrint As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      fn = .FontName
      
      .TableBorder = tbNone
      .FontSize = 16
      .FontBold = True
      .FontName = G_FONTNAMETOP

      .currentY = G_MARGINTOP
      
         strPrint = "|รายงานสรุปวัสดุประจำงวด (วัสดุสำนักงาน)|;"
         Call .AddTable("<5|^90|>5;", "", strPrint, mCol(), , , , , , True)
       
      .FontSize = 14
            
      pBCurY = .currentY + 20
      
      .StartTable
         
      If mPaymentPeriod = "12" Then
         strPrint = "||/|1|พ. 2-04;"
      ElseIf mPaymentPeriod = "24" Then
         strPrint = "|||1|พ. 2-04;"
      End If
      
      Call .AddTable(FRMT_REPORT1, "", strPrint, mCol(), , , , , False, True)
      
      Call .TableCell(12, tcFontSize, 1, 2, 1, 4)
      Call .TableCell(False, tcFontBold, 1, 5)
      Call .TableCell(12, tcFontSize, 1, 5)
      
      .EndTable
      
      pECurY = .currentY - 80
      pLong = pECurY - pBCurY
      pBCurX = .MarginLeft + mCol(1) + 50
      pECurX = .MarginLeft + mCol(2) - 50
      
      Call .DrawLine(pBCurX, pBCurY, pECurX, pBCurY) 'เส้นปิดบน
      Call .DrawLine(pBCurX, pECurY, pECurX, pECurY) 'เส้นปิดล่าง
      Call .DrawLine(pBCurX, pBCurY, pBCurX, pECurY) 'เส้นปิดซ้าย
      Call .DrawLine(pECurX, pBCurY, pECurX, pECurY) 'เส้นปิดขวา
      
      pBCurY = pECurY + 70
      
      .StartTable
      
      If mPaymentPeriod = "12" Then
         strPrint = "รายงานสรุปวัสดุประจำงวดที่|||2|ศูนย์เครื่องจักรกล: " & mOrgName & "|กรมทางหลวง;"
      ElseIf mPaymentPeriod = "24" Then
         strPrint = "รายงานสรุปวัสดุประจำงวดที่||/|2|ศูนย์เครื่องจักรกล: " & mOrgName & "|กรมทางหลวง;"
      End If
         
      Call .AddTable(">25|^2|^4|<5|>47|>17;", "", strPrint, mCol(), , , , , False, True)
      Call .TableCell(12, tcFontSize, 1, 2, 1, 4)
      Call .TableCell(14, tcFontSize, 1, 5)
      Call .TableCell(False, tcFontBold, 1, 5, 1, 5)
      Call .TableCell(10, tcFontSize, 1, 6, 1, 6)
      
      .EndTable
      
      pECurY = pBCurY + pLong
      
      Call .DrawLine(pBCurX, pBCurY, pECurX, pBCurY) 'เส้นปิดบน
      Call .DrawLine(pBCurX, pECurY, pECurX, pECurY) 'เส้นปิดล่าง
      Call .DrawLine(pBCurX, pBCurY, pBCurX, pECurY) 'เส้นปิดซ้าย
      Call .DrawLine(pECurX, pBCurY, pECurX, pECurY) 'เส้นปิดขวา
      
      pBCurY = pECurY + 70
      
      .StartTable
      
      If mPaymentPeriod = "12" Then
         strPrint = "เมื่อวันที่||/|31 มีนาคม " & mBudgetYear & "|เริ่มใช้ 1 ต.ค. 20;"
      ElseIf mPaymentPeriod = "24" Then
         strPrint = "เมื่อวันที่|||31 มีนาคม " & mBudgetYear & "|เริ่มใช้ 1 ต.ค. 20;"
      End If
      
      Call .AddTable(FRMT_REPORT1, "", strPrint, mCol(), , , , , False, True)
      Call .TableCell(12, tcFontSize, 1, 1, 1, 4)
      Call .TableCell(False, tcFontBold, 1, 5, 1, 5)
      Call .TableCell(10, tcFontSize, 1, 5, 1, 5)
      
      .EndTable
      
      pECurY = pBCurY + pLong
   
      Call .DrawLine(pBCurX, pBCurY, pECurX, pBCurY) 'เส้นปิดบน
      Call .DrawLine(pBCurX, pECurY, pECurX, pECurY) 'เส้นปิดล่าง
      Call .DrawLine(pBCurX, pBCurY, pBCurX, pECurY) 'เส้นปิดซ้าย
      Call .DrawLine(pECurX, pBCurY, pECurX, pECurY) 'เส้นปิดขวา
      
      pBCurY = pECurY + 70
      .StartTable
   
      If mPaymentPeriod = "12" Then
         strPrint = "เงินทุนหมุนเวียน|||30 กันยายน " & mBudgetYear & "|;"
      ElseIf mPaymentPeriod = "24" Then
         strPrint = "เงินทุนหมุนเวียน||/|30 กันยายน " & mBudgetYear & "|;"
      End If
      
      Call .AddTable(CONST_FORMAT_HEADER_LINE4, "", strPrint, mCol(), , , , , False, True)
      Call .TableCell(12, tcFontSize, 1, 1, 1, 4)
      Call .TableCell(False, tcFontBold, 1, 5, 1, 5)
      Call .TableCell(10, tcFontSize, 1, 5, 1, 5)
      
      .EndTable
      pECurY = pBCurY + pLong
      
      Call .DrawLine(pBCurX, pBCurY, pECurX, pBCurY) 'เส้นปิดบน
      Call .DrawLine(pBCurX, pECurY, pECurX, pECurY) 'เส้นปิดล่าง
      Call .DrawLine(pBCurX, pBCurY, pBCurX, pECurY) 'เส้นปิดซ้าย
      Call .DrawLine(pECurX, pBCurY, pECurX, pECurY) 'เส้นปิดขวา
      
      .FontName = fn
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   
   End With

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
Dim strPrint As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbAll
      .FontSize = 12
      .FontBold = False
   
      .StartTable
         
         strPrint = "ลำ" & vbCrLf & "ดับ" & vbCrLf & "ที่|ประเภทและชื่อวัสดุ|ขนาด|หน่วย|ยอดยกมาจากงวดก่อน|จำนวน||ยอดคงเหลือ|ราคา||จำนวนนับ" & vbCrLf & "-ขาด" & vbCrLf & "+เกิน;"
         Call .AddTable(FRMT_TABLE2, "", strPrint, mCol(), , , , , , True)
                           
         strPrint = "|ประเภทและชื่อวัสดุ|ขนาด|หน่วย||รับในงวดนี้|จ่ายในงวดนี้|ยอด|ต่อหน่วย|รวม|นับ;"
         Call .AddTable(FRMT_TABLE2, "", strPrint, mCol(), , , , , False, True)
         
         strPrint = "||||||||||;"
         Call .AddTable(FRMT_TABLE2, "", strPrint, mCol(), , , , , False, True)
                  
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

Private Function GetData(Optional lngErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim pData() As String
Dim i As Long
Dim RowCount As Long
Dim cls As clsPipeData

GetData = False

   sServiceName = "E10_RepEMSRA08"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REPORT_ORG_ID", mReportOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PAYMENT_PERIOD", mPaymentPeriod) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_ID", mOfficeMatTypeID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngErrCode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   Set cls = New clsPipeData
   ReDim pData(TCOL.C_COUNT) As String
   
   mOrgName = SASDGetValue(gSaSc, lngSout, "ORG_NAME")
   mBudgetYear = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   mPaymentPeriod = SASDGetValue(gSaSc, lngSout, "PAYMENT_PERIOD")
   mReporterName = SASDGetValue(gSaSc, lngSout, "REPORTER_NAME")
   mReporterPos = SASDGetValue(gSaSc, lngSout, "REPORTER_POS")
   mAuditorName = SASDGetValue(gSaSc, lngSout, "AUDITOR_NAME")
   mAuditorPos = SASDGetValue(gSaSc, lngSout, "AUDITOR_POS")
   mHeadOffName = SASDGetValue(gSaSc, lngSout, "HEAD_OFF_NAME")
   mHeadOffPos = SASDGetValue(gSaSc, lngSout, "HEAD_OFF_POS")

   With cls
   
      Call .init(gSaSc, ColumnPipe, RowCount, TCOL.C_COUNT, lngSout)
      
      Call .SetValue(TCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
      Call .SetValue(TCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(TCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(TCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(TCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(TCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(TCOL.C_OFFICE_MAT_SIZE, "OFFICE_MAT_SIZE")
      Call .SetValue(TCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(TCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(TCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(TCOL.C_BAL_FORWARD, "BAL_FORWARD")
      Call .SetValue(TCOL.C_REC_QTY, "REC_QTY")
      Call .SetValue(TCOL.C_PAY_QTY, "PAY_QTY")
      Call .SetValue(TCOL.C_REMAIN_QTY, "REMAIN_QTY")
      Call .SetValue(TCOL.C_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(TCOL.C_TOT_PRICE, "TOT_PRICE")
      Call .SetValue(TCOL.C_BAL_FORWARD_S, "BAL_FORWARD_S")
      Call .SetValue(TCOL.C_REC_QTY_S, "REC_QTY_S")
      Call .SetValue(TCOL.C_PAY_QTY_S, "PAY_QTY_S")
      
      For i = 0 To RowCount - 1
           
         pData(TCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(TCOL.C_OFFICE_MAT_TYPE_ID)
         pData(TCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(TCOL.C_OFFICE_MAT_TYPE_CODE)
         pData(TCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(TCOL.C_OFFICE_MAT_TYPE_NAME)
         pData(TCOL.C_OFFICE_MAT_ID) = .GetValue(TCOL.C_OFFICE_MAT_ID)
         pData(TCOL.C_OFFICE_MAT_CODE) = .GetValue(TCOL.C_OFFICE_MAT_CODE)
         pData(TCOL.C_OFFICE_MAT_NAME) = .GetValue(TCOL.C_OFFICE_MAT_NAME)
         pData(TCOL.C_OFFICE_MAT_SIZE) = .GetValue(TCOL.C_OFFICE_MAT_SIZE)
         pData(TCOL.C_UNIT_ID) = .GetValue(TCOL.C_UNIT_ID)
         pData(TCOL.C_UNIT_CODE) = .GetValue(TCOL.C_UNIT_CODE)
         pData(TCOL.C_UNIT_SHORT_NAME) = .GetValue(TCOL.C_UNIT_SHORT_NAME)
         pData(TCOL.C_BAL_FORWARD) = .GetValue(TCOL.C_BAL_FORWARD)
         pData(TCOL.C_REC_QTY) = .GetValue(TCOL.C_REC_QTY)
         pData(TCOL.C_PAY_QTY) = .GetValue(TCOL.C_PAY_QTY)
         pData(TCOL.C_REMAIN_QTY) = .GetValue(TCOL.C_REMAIN_QTY)
         
         pData(TCOL.C_UNIT_PRICE) = Format_Number(.GetValue(TCOL.C_UNIT_PRICE))
         pData(TCOL.C_TOT_PRICE) = Format_Number(.GetValue(TCOL.C_TOT_PRICE))
         
         pData(TCOL.C_BAL_FORWARD_S) = .GetValue(TCOL.C_BAL_FORWARD_S)
         pData(TCOL.C_REC_QTY_S) = .GetValue(TCOL.C_REC_QTY_S)
         pData(TCOL.C_PAY_QTY_S) = .GetValue(TCOL.C_PAY_QTY_S)

         mCArray.Add pData
      Next i
   End With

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

Dim sNowOfficeTypeID As Long
Dim sNewOfficeTypeID As Long

Dim strPrint As String
Dim strFormat As String

Dim i As Long
Dim iSeq As Long

   With mVSP

      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM + 1000
      .MarginTop = G_MARGINTOP
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .TableBorder = tbAll
   
      Call GetData(pErrCode)
   
      RecordCount = mCArray.ItemCount
      
      .StartDoc
      
         For i = 0 To RecordCount - 1
         
            sNewOfficeTypeID = mCArray(i + 1, TCOL.C_OFFICE_MAT_TYPE_ID)
            If sNowOfficeTypeID <> sNewOfficeTypeID Then
               
               Call .AddTable("<100|;", "", mCArray(i + 1, TCOL.C_OFFICE_MAT_TYPE_NAME) & "|;", mCol())
               
               iSeq = 1
               sNowOfficeTypeID = sNewOfficeTypeID
            End If
            
            strFormat = FRMT_DATA
            strPrint = iSeq & _
                       "|" & mCArray(i + 1, TCOL.C_OFFICE_MAT_NAME) & _
                       "|" & mCArray(i + 1, TCOL.C_OFFICE_MAT_SIZE) & _
                       "|" & mCArray(i + 1, TCOL.C_UNIT_SHORT_NAME) & _
                       "|" & mCArray(i + 1, TCOL.C_BAL_FORWARD) & _
                       "|" & mCArray(i + 1, TCOL.C_REC_QTY) & _
                       "|" & mCArray(i + 1, TCOL.C_PAY_QTY) & _
                       "|" & mCArray(i + 1, TCOL.C_REMAIN_QTY) & _
                       "|" & mCArray(i + 1, TCOL.C_UNIT_PRICE) & _
                       "|" & mCArray(i + 1, TCOL.C_TOT_PRICE) & _
                       "|" & "" & ";"
               
            Call .AddTable_MAdj(strFormat, strPrint, mCol(), "|0.90|0.90||||||||")
            
            iSeq = iSeq + 1

         Next i
   
      .EndDoc
   
   End With
   
   Call PrintOverlayPageNo(mVSP, , 2150) 'Only for EMSRA08
   
   ShowData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function
