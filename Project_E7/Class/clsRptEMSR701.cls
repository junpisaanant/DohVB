VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR701"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const SCREEN_ID = "EMSR701"
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String
Private mCol() As Long
Private curY As Double
Private Const MODULE_NAME As String = "clsRptEMSR701"
Private Const FRMT_REPORT1 = "^100|" & VSP_NEW_LINE
Private Const FRMT_TABLE1 = "^5|^30|^10|^10|^30|^15" & VSP_NEW_LINE
Private Const FRMT_TABLE2 = "^5|^30|^10|^10|^15|^15|^15" & VSP_NEW_LINE
Private Const FRMT_DATA = "^5|<30|<10|<10|>15|>15|>15" & VSP_NEW_LINE
Private Const FRMT_ENDPAGE = "^40|^30|^30" & VSP_NEW_LINE

Private m_Org_ID As String
Private m_BUDGET_YEAR As String
Private m_REPORT_DATE As String
Private m_PART_TYPE_ID As String

Private m_Org_Code As String
Private m_Org_Name As String
Private m_month As String

Private Const c_MB_Footer = 700
Private Const c_MB_Data = 1800

         
Private mAgrd As CGrdArray

Private Const C_Column = 18
Private Const INV_ID = 0
Private Const PART_TYPE_ID = 1
Private Const PART_TYPE_CODE = 2
Private Const PART_TYPE_NAME = 3
Private Const PART_ID = 4
Private Const PART_CODE = 5
Private Const PART_NAME = 6
Private Const MAKE_ID = 7
Private Const make_code = 8
Private Const MAKE_NAME = 9
Private Const RECEIVE_QTY = 10
Private Const PAY_QTY = 11
Private Const PRICE = 12
Private Const UNIT_ID = 13
Private Const UNIT_CODE = 14
Private Const UNIT_SHORT_NAME = 15
Private Const UNIT_NAME = 16
Private Const PART_SIZE = 17

Public Property Let c_ORG_CODE(pValue As String)
   m_Org_Code = pValue
End Property
Public Property Let c_ORG_NAME(pValue As String)
   m_Org_Name = pValue
End Property
Public Property Let c_MONTH(pValue As String)
   m_month = LongMonthTH(val(pValue))
End Property
Public Property Let C_ORG_ID(pValue As String)
   m_Org_ID = pValue
End Property
Public Property Let C_BUDGET_YEAR(pValue As String)
   m_BUDGET_YEAR = pValue
End Property
Public Property Let c_REPORT_DATE(pValue As String)
   m_REPORT_DATE = pValue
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

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim tmpstr As String
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim mb As Long
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mb = mVSP.MarginBottom
   
   If 1 = 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If
      
   mVSP.FontSize = 12
   mVSP.MarginBottom = c_MB_Footer
   mVSP.TableBorder = tbNone
'   tmpstr = "||;"
'   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   Call mVSP.FreeLine
   tmpstr = ".....................................|.....................................|....................................." & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())
   tmpstr = "เจ้าหน้าที่บัญชีพัสดุ|หัวหน้าพัสดุ|หัวหน้าหน่วยงาน" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_ENDPAGE, "", tmpstr, mCol())

   mVSP.FontBold = fb
   mVSP.FontSize = fz
   mVSP.TableBorder = tb
   mVSP.MarginBottom = mb
   
   Call PrintFooter
   
   If 1 = 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If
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
Dim tmpstr As String
Dim mCol() As Long
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.FontName = G_FONTNAMETOP
   With mVSP
      
'
'
      .FontSize = 16
      .FontBold = True
      .TableBorder = tbNone
'      .TextAlign = taCenterTop
'      .Text = "รายงานสรุปวัสดุประจำเดือน  " & m_month & " " & m_BUDGET_YEAR
            
      .StartTable
         Call .AddTable(">15|^70|>15" & VSP_NEW_LINE, "", "|รายงานสรุปวัสดุประจำเดือน  " & m_month & " " & m_BUDGET_YEAR & "|" & "กรมทางหลวง" & VSP_NEW_LINE, mCol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(10, tcFontSize, 1, 3)
      .EndTable
'      .FontSize = 10
'      .FontBold = False
'      .TextAlign = taRightTop
'      .Text = "กรมทางหลวง"
      
      .FontSize = 14
      .FontBold = True
      .TextAlign = taCenterTop
      If gCurrBudgetEquipType = "F" Then
         .Text = "เงินทุนหมุนเวียน"
      ElseIf gCurrBudgetEquipType = "B" Then
         .Text = "เงินงบประมาณ"
      End If
      
      .FontSize = 10
      .FontBold = False
      .TextAlign = taRightTop
      .Text = " "
      
      .FontSize = 14
      .FontBold = True
      .TextAlign = taCenterTop
      .Text = "ศูนย์เครื่องจักรกล " & m_Org_Name & "   รหัส " & m_Org_Code
      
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
   tmpstr = "||||จำนวน|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_TABLE1, "", tmpstr, mCol())
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mVSP.MarginLeft + mCol(4), mVSP.currentY) 'เส้นปิดบน
   
   tmpstr = "ลำดับ|ประเภทและชื่อวัสดุ|ขนาด|หน่วย|รับ|จ่าย|ราคา" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_TABLE2, "", tmpstr, mCol(), , , , , False)
   tmpstr = "ที่||||ในเดือนนี้|ในเดือนนี้|ต่อหน่วย" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_TABLE2, "", tmpstr, mCol(), , , , , False)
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
Dim i As Long
Dim pData() As String
Dim strPrint As String
Dim pMsgThai As String
   GetData = False

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", m_Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", m_BUDGET_YEAR) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "REPORT_DATE", m_REPORT_DATE) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_ID", m_PART_TYPE_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then
      GoTo BEFORE_EXIT
   End If
   
'   rcode = gSASc.CallService("E7_RepEMSR701", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call MsgBox("SASD Call Service Error : " & gSASc.GetLastError)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E7_RepEMSR701", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   
   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
      GetData = True
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
'      If val(sData) >= RET_INVALID_PRECONDITION Then
'         sData = gSASc.SASDGetValue(rcode, RET_MSG)
'         pMsgThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
'         Call GetResMsg(0, GetMsg(Load_Data_Fail, "ไม่ใช่หน่วยงานส่วนกลาง"), sData, vbCritical, MSG_TITLE_CRITICAL)
'      Else
'         sData = gSASc.SASDGetValue(rcode, RET_MSG)
'         Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'      End If
'      GoTo BEFORE_EXIT
   End If
   
      
   RecordCount = val(gSASc.SASDGetValue(rcode, ROW_COUNT))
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
         NowTypeId = mAgrd.data(i, PART_TYPE_CODE)
         If NextTypeId <> NowTypeId Then
            tmpstr = "|" & aPipe(mAgrd.data(i, PART_TYPE_NAME)) & "||||" & VSP_NEW_LINE
            mVSP.FontBold = True
            Call mVSP.AddTable(FRMT_DATA, "", tmpstr, mCol())
            mVSP.FontBold = False
            NextTypeId = NowTypeId
            seq = 0
         End If
         seq = seq + 1
         tmpstr = aPipe(seq) & aPipe(mAgrd.data(i, PART_NAME)) & aPipe(mAgrd.data(i, PART_SIZE))
         tmpstr = tmpstr & aPipe(mAgrd.data(i, UNIT_SHORT_NAME)) & aPipe(N02Dash(mAgrd.data(i, RECEIVE_QTY), "#,##0"))
         tmpstr = tmpstr & aPipe(N02Dash(mAgrd.data(i, PAY_QTY), "#,##0")) & N02Dash(mAgrd.data(i, PRICE), "#,##0.00") & VSP_NEW_LINE
         Call mVSP.AddTable(FRMT_DATA, "", tmpstr, mCol())
      Next i
   mVSP.EndDoc
      Call PrintOverlayPageNo(mVSP, 14900, 840)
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
