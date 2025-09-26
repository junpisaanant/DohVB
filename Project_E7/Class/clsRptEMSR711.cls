VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR711"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const SCREEN_ID = "EMSR711"
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String
Private mCol() As Long
Private curY As Double
Private Const MODULE_NAME As String = "clsRptEMSR711"
Private Const FRMT_REPORT1 = "^100|" & VSP_NEW_LINE
Private Const FRMT_HEADER_1 = "^5|^24|^5|^8|^44|0|0|0|0|0|^14" & VSP_NEW_LINE
Private Const FRMT_HEADER_2 = "^5|^24|^5|^8|^7|^7|^7|^7|^8|^8|^14" & VSP_NEW_LINE
Private Const FRMT_DETAIL = "^5|<24|^5|>8|>7|>7|>7|>7|>8|>8|<14" & VSP_NEW_LINE
Private Const FRMT_SUM = "0|^34|0|>8|>7|>7|>7|>7|>8|>8|<14" & VSP_NEW_LINE


'5|24|5|8|7|7|7|7|8|8|14
Private COLUMN_ADJUST As String
Private SUM_TOTAL() As Double
Private SUM_TOTAL_ALL() As Double

Private mAgrd As CGrdArray
Private Const CONST_ADJ_Y = 100
Private m_BUDGET_YEAR As String

Private Const C_RPT_COL_COUNT = 11
Private Const Org_ID = 0
Private Const Org_Code = 1
Private Const Org_Name = 2
Private Const TOT_STOCK = 3
Private Const STATUS_A = 4
Private Const STATUS_B = 5
Private Const STATUS_C = 6
Private Const STATUS_D = 7
Private Const STATUS_E = 8
Private Const STATUS_F = 9
Private Const Remark = 10

Public Property Let C_BUDGET_YEAR(pValue As String)
   m_BUDGET_YEAR = pValue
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

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   Dim tbdTemp As TableBorderSettings
   Dim tmpstr As String

   If mVSP.SaveFile Then
      If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If

   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbNone
   mVSP.FontName = G_SRH_FONTNAMEHEADER
   mVSP.FontSize = G_SRH_FONTSIZEHEADER
   mVSP.FontBold = G_SRH_FONTBOLDHEADER

   mVSP.TableBorder = tbdTemp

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
   Call mAgrd.Init(C_RPT_COL_COUNT)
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
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim mb As Long
   tb = mVSP.TableBorder
   fz = mVSP.FontSize
   fb = mVSP.FontBold
   mb = mVSP.MarginBottom
   mVSP.MarginBottom = G_MARGINBOTTOM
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

      If gCurrBudgetEquipType = "F" Then
         tmpstr = gBudgetType.NonGov_Desc
      ElseIf gCurrBudgetEquipType = "B" Then
         tmpstr = gBudgetType.Gov_Desc
      End If

      .TableBorder = tbNone
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP
      .TextAlign = taCenterTop

      .StartTable
         Call .AddTable(">10|^80|>10" & VSP_NEW_LINE, "", "|สรุปผลการตรวจสอบพัสดุคงคลัง ประจำปีงบประมาณ " & m_BUDGET_YEAR & "|" & VSP_NEW_LINE, mCol())
         Call .TableCell(10, tcFontSize, 1, 3)
         Call .TableCell(False, tcFontBold, 1, 3)
      .EndTable
      Call .AddTable(">10|^80|<10" & VSP_NEW_LINE, "", "|" & tmpstr & "|", mCol())
      Call .AddTable(">10|^80|<10" & VSP_NEW_LINE, "", "|ของหน่วยงานต่างๆ" & "|", mCol())

      .FreeLine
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
Dim tmpstr As String
Dim i As Long
Dim tbdTemp As TableBorderSettings

   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbColumns
   mVSP.FontSize = G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER

   curY = mVSP.currentY
   Call DrawLineHorizonSpecial(mVSP, mCol, FRMT_HEADER_1, 1, C_RPT_COL_COUNT)  'เส้นปิดบน

   tmpstr = "ลำดับ|หน่วยงาน|รหัส|จำนวน|สภาพ||||||หมายเหตุ" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_HEADER_1, "", tmpstr, mCol(), , , , , False)
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_HEADER_1, 5, C_RPT_COL_COUNT - 1)

   tmpstr = "ที่||หน่วยงาน|วัสดุคงเหลือ|ดี|ชำรุด|เสื่อมสภาพ|สูญไป|เก็บไว้นาน|หมดความจำเป็น|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_HEADER_2, "", tmpstr, mCol(), , , , , False)

   tmpstr = "|||หน่วย|||||ไม่นำไปใช้งาน|ต้องใช้ในราชการ|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_HEADER_2, "", tmpstr, mCol(), , , , , False)

   Call DrawLineHorizonSpecial(mVSP, mCol, FRMT_HEADER_2, 1, C_RPT_COL_COUNT)  'เส้นปิดล่าง
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา
   curY = mVSP.currentY

   mVSP.TableBorder = tbdTemp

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
Dim pMsg As String
Dim pMsgDetail As String

   GetData = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", m_BUDGET_YEAR) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E7_RepEMSR711", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   pMsg = gSASc.SASDGetValue(rcode, RET_MSG)
   pMsgDetail = gSASc.SASDGetValue(rcode, RET_MSG_TH)

   If val(sData) = RET_DATA_NOT_FOUND Then
      GetData = True
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_INVALID_PRECONDITION Then
      gDetail = pMsg
      MsgBox GetMsg(Load_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   RecordCount = val(gSASc.SASDGetValue(rcode, row_count))
   If RecordCount > 0 Then
      ReDim pData(0 To C_RPT_COL_COUNT - 1)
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
Dim seq As Long

   mVSP.Orientation = orLandscape
   mVSP.MarginLeft = 600
   mVSP.MarginRight = 600
   mVSP.MarginBottom = G_MARGINBOTTOM
   mVSP.MarginTop = 600
   mVSP.FontSize = G_FONTSIZEDETAIL
   mVSP.TableBorder = tbColumns
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   COLUMN_ADJUST = "0|0.85|0|0|0|0|0|0|0|0|0|;"

   If Not GetData Then
      GoTo BEFORE_EXIT
   End If

   RecordCount = mAgrd.ItemCount
   mVSP.StartDoc

   ReDim SUM_TOTAL(TOT_STOCK To STATUS_F) As Double
   ReDim SUM_TOTAL_ALL(TOT_STOCK To STATUS_F) As Double

   For i = 1 To RecordCount
      curY = mVSP.currentY
      seq = seq + 1

      tmpstr = aPipe(seq) & _
               aPipe(mAgrd.Data(i, Org_Name)) & _
               aPipe(mAgrd.Data(i, Org_Code))

      If mAgrd.Data(i, TOT_STOCK) = 0 Then
         tmpstr = tmpstr & aPipe("")
      Else
         tmpstr = tmpstr & aPipe(mAgrd.Data(i, TOT_STOCK), "#,##0")
      End If

      If mAgrd.Data(i, STATUS_A) = 0 Then
         tmpstr = tmpstr & aPipe("")
      Else
         tmpstr = tmpstr & aPipe(mAgrd.Data(i, STATUS_A), "#,##0")
      End If

      If mAgrd.Data(i, STATUS_B) = 0 Then
         tmpstr = tmpstr & aPipe("")
      Else
         tmpstr = tmpstr & aPipe(mAgrd.Data(i, STATUS_B), "#,##0")
      End If

      If mAgrd.Data(i, STATUS_C) = 0 Then
         tmpstr = tmpstr & aPipe("")
      Else
         tmpstr = tmpstr & aPipe(mAgrd.Data(i, STATUS_C), "#,##0")
      End If

      If mAgrd.Data(i, STATUS_D) = 0 Then
         tmpstr = tmpstr & aPipe("")
      Else
         tmpstr = tmpstr & aPipe(mAgrd.Data(i, STATUS_D), "#,##0")
      End If

      If mAgrd.Data(i, STATUS_E) = 0 Then
         tmpstr = tmpstr & aPipe("")
      Else
         tmpstr = tmpstr & aPipe(mAgrd.Data(i, STATUS_E), "#,##0")
      End If

      If mAgrd.Data(i, STATUS_F) = 0 Then
         tmpstr = tmpstr & aPipe("")
      Else
         tmpstr = tmpstr & aPipe(mAgrd.Data(i, STATUS_F), "#,##0")
      End If

      tmpstr = tmpstr & mAgrd.Data(i, Remark) & VSP_NEW_LINE

      Call mVSP.AddTable_MAdj(FRMT_DETAIL, tmpstr, mCol(), COLUMN_ADJUST)
      Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_DETAIL, 1, C_RPT_COL_COUNT)  'เส้นปิดล่าง
      Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
      Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา
      Call sumtotal(i)
   Next i

   Call sumtotal_All
   Call PrintSumTotal_ALL

   mVSP.EndDoc
   Call PrintOverlayPageNo(mVSP, , 840)

   ShowData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function

Private Sub PrintSumTotal_ALL()
On Error GoTo ErrHandle
Dim yy As Double
Dim tbdTemp As TableBorderSettings
Dim tmpstr As String
Dim i As Long

   mVSP.Orientation = orLandscape
   mVSP.MarginLeft = 600
   mVSP.MarginRight = 600
   mVSP.MarginBottom = G_MARGINBOTTOM
   mVSP.MarginTop = 600
   mVSP.FontSize = G_FONTSIZEDETAIL
   mVSP.TableBorder = tbColumns
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   COLUMN_ADJUST = "0|0|0|0|0|0|0|0|0|0|0|;"

   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbNone
   yy = mVSP.currentY

   tmpstr = "|ผลรวมทั้งหมด||"

   If SUM_TOTAL_ALL(TOT_STOCK) = 0 Then
      tmpstr = tmpstr & aPipe("")
   Else
      tmpstr = tmpstr & aPipe(SUM_TOTAL_ALL(TOT_STOCK), "#,##0")
   End If

   If SUM_TOTAL_ALL(STATUS_A) = 0 Then
      tmpstr = tmpstr & aPipe("")
   Else
      tmpstr = tmpstr & aPipe(SUM_TOTAL_ALL(STATUS_A), "#,##0")
   End If

   If SUM_TOTAL_ALL(STATUS_B) = 0 Then
      tmpstr = tmpstr & aPipe("")
   Else
      tmpstr = tmpstr & aPipe(SUM_TOTAL_ALL(STATUS_B), "#,##0")
   End If

   If SUM_TOTAL_ALL(STATUS_C) = 0 Then
      tmpstr = tmpstr & aPipe("")
   Else
      tmpstr = tmpstr & aPipe(SUM_TOTAL_ALL(STATUS_C), "#,##0")
   End If

   If SUM_TOTAL_ALL(STATUS_D) = 0 Then
      tmpstr = tmpstr & aPipe("")
   Else
      tmpstr = tmpstr & aPipe(SUM_TOTAL_ALL(STATUS_D), "#,##0")
   End If

   If SUM_TOTAL_ALL(STATUS_E) = 0 Then
      tmpstr = tmpstr & aPipe("")
   Else
      tmpstr = tmpstr & aPipe(SUM_TOTAL_ALL(STATUS_E), "#,##0")
   End If

   If SUM_TOTAL_ALL(STATUS_F) = 0 Then
      tmpstr = tmpstr & aPipe("")
   Else
      tmpstr = tmpstr & aPipe(SUM_TOTAL_ALL(STATUS_F), "#,##0")
   End If

   tmpstr = tmpstr & VSP_NEW_LINE
   Call mVSP.AddTable_MAdj(FRMT_SUM, tmpstr, mCol(), COLUMN_ADJUST)
   
   Call DrawLineHorizonSpecial(mVSP, mCol(), FRMT_SUM, 1, C_RPT_COL_COUNT)  'เส้นปิดล่าง
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา

   For i = 4 To C_RPT_COL_COUNT
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_SUM, i, mVSP.currentY, yy)
   Next i

   mVSP.TableBorder = tbdTemp

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSumTotal_All")
   Err.Raise gErrhandler.LastErrNo, "PrintSumTotal_All", gErrhandler.LastErrMsg
End Sub

Private Sub sumtotal_All()
On Error GoTo ErrHandle

   SUM_TOTAL_ALL(TOT_STOCK) = SUM_TOTAL_ALL(TOT_STOCK) + SUM_TOTAL(TOT_STOCK)
   SUM_TOTAL_ALL(STATUS_A) = SUM_TOTAL_ALL(STATUS_A) + SUM_TOTAL(STATUS_A)
   SUM_TOTAL_ALL(STATUS_B) = SUM_TOTAL_ALL(STATUS_B) + SUM_TOTAL(STATUS_B)
   SUM_TOTAL_ALL(STATUS_C) = SUM_TOTAL_ALL(STATUS_C) + SUM_TOTAL(STATUS_C)
   SUM_TOTAL_ALL(STATUS_D) = SUM_TOTAL_ALL(STATUS_D) + SUM_TOTAL(STATUS_D)
   SUM_TOTAL_ALL(STATUS_E) = SUM_TOTAL_ALL(STATUS_E) + SUM_TOTAL(STATUS_E)
   SUM_TOTAL_ALL(STATUS_F) = SUM_TOTAL_ALL(STATUS_F) + SUM_TOTAL(STATUS_F)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "sumtotal_All")
   Err.Raise gErrhandler.LastErrNo, "sumtotal_All", gErrhandler.LastErrMsg
End Sub

Private Sub sumtotal(index As Long)
On Error GoTo ErrHandle

   SUM_TOTAL(TOT_STOCK) = SUM_TOTAL(TOT_STOCK) + Format(mAgrd.Data(index, TOT_STOCK), "#,##0")
   SUM_TOTAL(STATUS_A) = SUM_TOTAL(STATUS_A) + Format(mAgrd.Data(index, STATUS_A), "#,##0")
   SUM_TOTAL(STATUS_B) = SUM_TOTAL(STATUS_B) + Format(mAgrd.Data(index, STATUS_B), "#,##0")
   SUM_TOTAL(STATUS_C) = SUM_TOTAL(STATUS_C) + Format(mAgrd.Data(index, STATUS_C), "#,##0")
   SUM_TOTAL(STATUS_D) = SUM_TOTAL(STATUS_D) + Format(mAgrd.Data(index, STATUS_D), "#,##0")
   SUM_TOTAL(STATUS_E) = SUM_TOTAL(STATUS_E) + Format(mAgrd.Data(index, STATUS_E), "#,##0")
   SUM_TOTAL(STATUS_F) = SUM_TOTAL(STATUS_F) + Format(mAgrd.Data(index, STATUS_F), "#,##0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumTotal")
   Err.Raise gErrhandler.LastErrNo, "SumTotal", gErrhandler.LastErrMsg
End Sub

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

Private Function CalTextHeight(ByVal textFormat As String, ByVal textCal As String) As Double
   mVSP.CalcTable = VSP_CalTable(textFormat, mVSP.PageWidth - mVSP.MarginLeft - mVSP.MarginRight, mCol(), VSP_NEW_LINE) & textCal
   CalTextHeight = mVSP.TextHei
End Function

