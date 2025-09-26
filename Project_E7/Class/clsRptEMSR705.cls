VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR705"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const SCREEN_ID = "EMSR705"
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String
Private mCol() As Long
Private curY As Double
Private Const MODULE_NAME As String = "clsRptEMSR705"
Private Const FRMT_REPORT1 = "^100|" & VSP_NEW_LINE
Private Const FRMT_TABLE1 = "^5|^14|^5|^7|^16|^41|^6|^6" & VSP_NEW_LINE
Private Const FRMT_TABLE2 = "^5|^14|^5|^7|^8|^8|^6|^6|^6|^6|^8|^9|^6|^6" & VSP_NEW_LINE
Private Const FRMT_DATA = "^5|<14|>5|<7|>8|>8|>6|>6|>6|>6|>8|>9|^6|^6" & VSP_NEW_LINE

Private mAgrd As CGrdArray
Private Const CONST_ADJ_Y = 100

Private m_COMM1_NAME As String
Private m_COMM1_POS As String
Private m_COMM2_NAME As String
Private m_COMM2_POS As String
Private m_COMM3_NAME As String
Private m_COMM3_POS As String
Private m_AUDIT_START_DATE As String
Private m_AUDIT_END_DATE As String

Private m_NameHei As Double

Private m_REPORT_ORG_ID As String
Private m_BUDGET_YEAR As String
Private m_PART_TYPE_ID As String

Private m_Org_Code As String
Private m_Org_Name As String
Private m_flagLastRow As Boolean

Private Const C_Column = 33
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
Private Const TOT_STOCK = 13
Private Const PRICE = 14
Private Const UNIT_ID = 15
Private Const UNIT_CODE = 16
Private Const UNIT_SHORT_NAME = 17
Private Const STATUS_A = 18
Private Const STATUS_B = 19
Private Const STATUS_C = 20
Private Const STATUS_D = 21
Private Const STATUS_E = 22
Private Const STATUS_F = 23
Private Const Remark = 24
Private Const COMMITTEE1_NAME = 25
Private Const COMMITTEE1_POS = 26
Private Const COMMITTEE2_NAME = 27
Private Const COMMITTEE2_POS = 28
Private Const COMMITTEE3_NAME = 29
Private Const COMMITTEE3_POS = 30
Private Const AUDIT_START_DATE = 31
Private Const AUDIT_END_DATE = 32

Private Const PRINT_SIGN_LAST As Boolean = False

Public Property Let c_ORG_CODE(pValue As String)
   m_Org_Code = pValue
End Property
Public Property Let c_ORG_NAME(pValue As String)
   m_Org_Name = pValue
End Property
Public Property Let c_REPORT_ORG_ID(pValue As String)
   m_REPORT_ORG_ID = pValue
End Property
Public Property Let C_BUDGET_YEAR(pValue As String)
   m_BUDGET_YEAR = pValue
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

Public Property Let c_AUDIT_START_DATE(pValue As String)
  m_AUDIT_START_DATE = pValue
End Property

Public Property Let c_AUDIT_END_DATE(pValue As String)
  m_AUDIT_END_DATE = pValue
End Property

Public Property Let COMM1_NAME(pValue As String)
    m_COMM1_NAME = pValue
End Property

Public Property Let COMM1_POS(pValue As String)
    m_COMM1_POS = pValue
End Property

Public Property Let COMM2_NAME(pValue As String)
    m_COMM2_NAME = pValue
End Property

Public Property Let COMM2_POS(pValue As String)
    m_COMM2_POS = pValue
End Property

Public Property Let COMM3_NAME(pValue As String)
    m_COMM3_NAME = pValue
End Property

Public Property Let COMM3_POS(pValue As String)
    m_COMM3_POS = pValue
End Property

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   Dim tmpstr As String
   Dim tmpFormat As String
   Dim y1 As Long
   Dim fb As Boolean
   Dim fz As Long
   Dim tb As Long
   Dim pw As Long
   Dim mb As Long
   
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mb = mVSP.MarginBottom
   
   If mVSP.SaveFile Then
      If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If
 
   mVSP.FontBold = False
   mVSP.FontSize = 12
   mVSP.MarginBottom = G_MARGINBOTTOM
   mVSP.TableBorder = tbNone
   If Not m_flagLastRow Then
      Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิดล่าง
      Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
      Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา
   End If

   If m_flagLastRow Then
       
      If PRINT_SIGN_LAST Then
            Dim txtFree As Double
            txtFree = CalTextHeight(FRMT_DATA, "|||||||||||||" & VSP_NEW_LINE)
            While (mVSP.currentY + m_NameHei + txtFree < mVSP.PageHeightBeforeNewPage)
               Call mVSP.AddTable(FRMT_DATA, "", "|||||||||||||", mCol())
            Wend
      End If
       
      mVSP.currentY = mVSP.PageHeightBeforeNewPage - m_NameHei
      Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิดล่าง
      Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
      Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 1, curY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 2, curY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 3, curY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 4, curY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 5, curY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 6, curY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 7, curY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 8, curY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 9, curY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 10, curY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 11, curY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 12, curY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 13, curY, mVSP.currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol(), FRMT_DATA, 14, curY, mVSP.currentY)
      
      Call mVSP.AddTable(FRMT_TABLE1, "", "|||||||" & VSP_NEW_LINE, mCol())
          
      tmpFormat = ">50|^10|^5|^10|25" & VSP_NEW_LINE
      tmpstr = "คณะกรรมการฯ เริ่มทำการตรวจสอบวันที่|" & m_AUDIT_START_DATE & "|ถึงวันที่|" & m_AUDIT_END_DATE & "|" & VSP_NEW_LINE
      Call mVSP.AddTable(tmpFormat, "", tmpstr, mCol())
      mVSP.penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mCol(), tmpFormat, 2, 2)
      Call DrawLineHorizonSpecial(mVSP, mCol(), tmpFormat, 4, 4)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
    
      tmpFormat = ">40|^25|<35" & VSP_NEW_LINE
      tmpstr = "ลงชื่อ||ประธานกรรมการ" & VSP_NEW_LINE
      Call mVSP.AddTable(tmpFormat, "", tmpstr, mCol())
      mVSP.penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mCol(), tmpFormat, 2, 2)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
      If m_COMM1_NAME <> "" Then
         tmpstr = "|( " & m_COMM1_NAME & " )|" & VSP_NEW_LINE
      Else
         tmpstr = "(|" & m_COMM1_NAME & "|)" & VSP_NEW_LINE
      End If
      Call mVSP.AddTable(tmpFormat, "", tmpstr, mCol())
      tmpstr = "ตำแหน่ง|" & m_COMM1_POS & "|" & VSP_NEW_LINE
      Call mVSP.AddTable_MAdj(tmpFormat, tmpstr, mCol(), "|0.95|")
   
      tmpstr = "ลงชื่อ||กรรมการ" & VSP_NEW_LINE
      Call mVSP.AddTable(tmpFormat, "", tmpstr, mCol())
      mVSP.penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mCol(), tmpFormat, 2, 2)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
      If m_COMM2_NAME <> "" Then
         tmpstr = "|( " & m_COMM2_NAME & " )|" & VSP_NEW_LINE
      Else
         tmpstr = "(|" & m_COMM2_NAME & "|)" & VSP_NEW_LINE
      End If
      Call mVSP.AddTable(tmpFormat, "", tmpstr, mCol())
      tmpstr = "ตำแหน่ง|" & m_COMM2_POS & "|" & VSP_NEW_LINE
      Call mVSP.AddTable_MAdj(tmpFormat, tmpstr, mCol(), "|0.95|")
   
      tmpstr = "ลงชื่อ||กรรมการ" & VSP_NEW_LINE
      Call mVSP.AddTable(tmpFormat, "", tmpstr, mCol())
      mVSP.penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mCol(), tmpFormat, 2, 2)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
      If m_COMM3_NAME <> "" Then
         tmpstr = "|( " & m_COMM3_NAME & " )|" & VSP_NEW_LINE
      Else
         tmpstr = "(|" & m_COMM3_NAME & "|)" & VSP_NEW_LINE
      End If
      Call mVSP.AddTable(tmpFormat, "", tmpstr, mCol())
      tmpstr = "ตำแหน่ง|" & m_COMM3_POS & "|" & VSP_NEW_LINE
      Call mVSP.AddTable_MAdj(tmpFormat, tmpstr, mCol(), "|0.95|")
      
   End If
   
   mVSP.MarginBottom = mb
   mVSP.FontBold = fb
   mVSP.FontSize = fz
   mVSP.TableBorder = tb
   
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
Dim tmpstr2 As String
Dim pCol() As Long
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.FontName = G_FONTNAMETOP
   With mVSP
   
      If gCurrBudgetEquipType = "F" Then
          tmpstr = "เงินทุนหมุนเวียน"
      ElseIf gCurrBudgetEquipType = "B" Then
          tmpstr = "เงินงบประมาณ"
      End If
      .TableBorder = tbNone
      .FontSize = 14
      .FontBold = True
      
      .StartTable
         Call .AddTable(">10|^80|>10" & VSP_NEW_LINE, "", "|บัญชีตรวจสอบพัสดุคงคลังประจำปีงบประมาณ " & m_BUDGET_YEAR & "|กรมทางหลวง" & VSP_NEW_LINE, pCol)
         Call .TableCell(10, tcFontSize, 1, 3)
         Call .TableCell(False, tcFontBold, 1, 3)
      .EndTable
     Call .AddTable(">10|^80|<10" & VSP_NEW_LINE, "", "|" & tmpstr & "|", pCol)
'
'      .FontSize = 14
'      .FontBold = True
'      .TextAlign = taCenterTop
'
'      .Text = "บัญชีตรวจสอบพัสดุคงคลังประจำปีงบประมาณ " & m_BUDGET_YEAR
'
'      .FreeLine
''      .FontSize = 10
''      .FontBold = False
''      .TextAlign = taRightTop
''      .Text = "กรมทางหลวง"
'
'      .FontSize = 14
'      .FontBold = True
'      .TextAlign = taCenterTop
'      If gCurrBudgetEquipType = "F" Then
'         .Text = "เงินทุนหมุนเวียน"
'      ElseIf gCurrBudgetEquipType = "B" Then
'         .Text = "เงินงบประมาณ"
'      End If
'
'      .FontSize = 10
'      .FontBold = False
'      .TextAlign = taRightTop
'      .Text = " "
'
      .FontSize = 14
      .FontBold = True
      .TextAlign = taCenterTop


      If m_Org_Code = "" Then
         .Text = "ศูนย์เครื่องจักรกล " & m_Org_Name & "   รหัส " & gUser.Org_Code
      Else
         .Text = "ศูนย์เครื่องจักรกล " & m_Org_Name & "   รหัส " & m_Org_Code
      End If
      '16/11/2547
'      .TableBorder = tbNone
'      If m_Org_Code = "" Then
'         tmpstr2 = "|ศูนย์เครื่องจักรกล " & m_Org_Name & "   รหัส " & gUser.Org_Code & "|;"
'      Else
'         tmpstr2 = "|ศูนย์เครื่องจักรกล " & m_Org_Name & "   รหัส " & m_Org_Code & "|;"
'      End If
'      Call .AddTable(">10|^80|<10;", "", tmpstr2, pCOl)
       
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
   tmpstr = "ลำ||จำนวน|หน่วย|ราคา|สภาพ|ความเห็น|" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_TABLE1, "", tmpstr, mCol(), , , , , False)
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mVSP.MarginLeft + mCol(5), mVSP.currentY) 'เส้นปิดบน
   
   tmpstr = "ดับ|ประเภทและชื่อวัสดุ|คงเหลือ|นับ|ต่อหน่วย|รวม|ดี|ชำรุด|เสื่อม|สูญไป|เก็บไว้นานไม่|หมดความจำเป็น|ของคณะ|รหัส" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_TABLE2, "", tmpstr, mCol(), , , , , False)
   tmpstr = "ที่||||||||คุณภาพ||นำไปใช้งาน|ต้องใช้ในราชการ|กรรมการฯ|พัสดุ" & VSP_NEW_LINE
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
Dim lngRowCount As Long
Dim i As Long
Dim pData() As String
Dim strprint As String
Dim pCol() As Long
Dim pMsg As String
Dim pMsgDetail As String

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
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_ID", m_PART_TYPE_ID) Then
      GoTo BEFORE_EXIT
   End If
   
'   rcode = gSASc.CallService("E7_RepEMSR705", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call MsgBox("SASD Call Service Error : " & gSASc.GetLastError)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E7_RepEMSR705", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   pMsg = gSASc.SASDGetValue(rcode, RET_MSG)
   pMsgDetail = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   
   If val(sData) = RET_DATA_NOT_FOUND Then
'      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
      
      m_Org_Code = SASDGetValue(gSASc, rcode, "ORG_CODE")
      m_Org_Name = SASDGetValue(gSASc, rcode, "ORG_NAME")
      m_AUDIT_START_DATE = ThaiDate(SASDGetValue(gSASc, rcode, "AUDIT_START_DATE"))
      m_AUDIT_END_DATE = ThaiDate(SASDGetValue(gSASc, rcode, "AUDIT_END_DATE"))
      m_COMM1_NAME = SASDGetValue(gSASc, rcode, "COMMITTEE1_NAME")
      m_COMM1_POS = SASDGetValue(gSASc, rcode, "COMMITTEE1_POS")
      m_COMM2_NAME = SASDGetValue(gSASc, rcode, "COMMITTEE2_NAME")
      m_COMM2_POS = SASDGetValue(gSASc, rcode, "COMMITTEE2_POS")
      m_COMM3_NAME = SASDGetValue(gSASc, rcode, "COMMITTEE3_NAME")
      m_COMM3_POS = SASDGetValue(gSASc, rcode, "COMMITTEE3_POS")
      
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

   mVSP.Orientation = orLandscape
   mVSP.MarginLeft = 600
   mVSP.MarginRight = 600
   mVSP.MarginBottom = G_MARGINBOTTOM
   mVSP.MarginTop = 600
   mVSP.FontSize = 12
   mVSP.TableBorder = tbColumns
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
   m_flagLastRow = False
    If mAgrd.ItemCount = 0 Then m_flagLastRow = True
   
   RecordCount = mAgrd.ItemCount
   If RecordCount > 0 Then
      m_Org_Code = mAgrd.data(1, Org_Code)
      m_Org_Name = mAgrd.data(1, Org_Name)
      
      m_COMM1_NAME = ""
      m_COMM1_POS = ""
      m_COMM2_NAME = ""
      m_COMM2_POS = ""
      m_COMM3_NAME = ""
      m_COMM3_POS = ""
   End If
   
   
         
   mVSP.StartDoc
      
   If RecordCount = 0 Then m_NameHei = CalPrintName
   
   For i = 1 To RecordCount
      NowTypeId = mAgrd.data(i, PART_TYPE_CODE)
      If NextTypeId <> NowTypeId Then
         tmpstr = "|" & aPipe(mAgrd.data(i, PART_TYPE_NAME)) & "|||||||||||" & VSP_NEW_LINE
         mVSP.FontBold = True
         Call mVSP.AddTable(FRMT_DATA, "", tmpstr, mCol())
         mVSP.FontBold = False
         NextTypeId = NowTypeId
         seq = 0
      End If
      seq = seq + 1
      
      If m_COMM1_NAME = "" Then
         m_COMM1_NAME = mAgrd.data(i, COMMITTEE1_NAME)
         m_COMM1_POS = mAgrd.data(i, COMMITTEE1_POS)
         m_COMM2_NAME = mAgrd.data(i, COMMITTEE2_NAME)
         m_COMM2_POS = mAgrd.data(i, COMMITTEE2_POS)
         m_COMM3_NAME = mAgrd.data(i, COMMITTEE3_NAME)
         m_COMM3_POS = mAgrd.data(i, COMMITTEE3_POS)
         m_NameHei = CalPrintName
         m_AUDIT_START_DATE = mAgrd.data(i, AUDIT_START_DATE)
         m_AUDIT_END_DATE = mAgrd.data(i, AUDIT_END_DATE)
         If m_AUDIT_START_DATE <> "" Then
            m_AUDIT_START_DATE = ThaiDate(m_AUDIT_START_DATE)
         End If
         If m_AUDIT_END_DATE <> "" Then
            m_AUDIT_END_DATE = ThaiDate(m_AUDIT_END_DATE)
         End If
      End If
      
      tmpstr = aPipe(seq) & aPipe(mAgrd.data(i, PART_NAME)) & aPipe(mAgrd.data(i, TOT_STOCK), "#,##0")
      tmpstr = tmpstr & aPipe(mAgrd.data(i, UNIT_SHORT_NAME)) & aPipe(N02Dash(mAgrd.data(i, PRICE), "#,##0.00"))
      tmpstr = tmpstr & aPipe(N02Dash(val(mAgrd.data(i, PRICE)) * val(mAgrd.data(i, TOT_STOCK)), "#,##0.00"))
      If mAgrd.data(i, STATUS_A) = 0 Then
         tmpstr = tmpstr & aPipe("")
      Else
         tmpstr = tmpstr & aPipe(mAgrd.data(i, STATUS_A), "#,##0")
      End If
      If mAgrd.data(i, STATUS_B) = 0 Then
         tmpstr = tmpstr & aPipe("")
      Else
         tmpstr = tmpstr & aPipe(mAgrd.data(i, STATUS_B), "#,##0")
      End If
      If mAgrd.data(i, STATUS_C) = 0 Then
         tmpstr = tmpstr & aPipe("")
      Else
         tmpstr = tmpstr & aPipe(mAgrd.data(i, STATUS_C), "#,##0")
      End If
      If mAgrd.data(i, STATUS_D) = 0 Then
         tmpstr = tmpstr & aPipe("")
      Else
         tmpstr = tmpstr & aPipe(mAgrd.data(i, STATUS_D), "#,##0")
      End If
      If mAgrd.data(i, STATUS_E) = 0 Then
         tmpstr = tmpstr & aPipe("")
      Else
         tmpstr = tmpstr & aPipe(mAgrd.data(i, STATUS_E), "#,##0")
      End If
      If mAgrd.data(i, STATUS_F) = 0 Then
         tmpstr = tmpstr & aPipe("")
      Else
         tmpstr = tmpstr & aPipe(mAgrd.data(i, STATUS_F), "#,##0") ' & "|;"
      End If
      tmpstr = tmpstr & aPipe(mAgrd.data(i, Remark)) & "|" & VSP_NEW_LINE
              
      If i = RecordCount Then
         If mVSP.currentY + CalTextHeight(FRMT_DATA, tmpstr) + m_NameHei > mVSP.PageHeightBeforeNewPage Then
             mVSP.NewPage
         End If
      End If
      
      Call mVSP.AddTable_MAdj(FRMT_DATA, tmpstr, mCol(), "0|0.85|0|0|0|0|0|0|0|0|0|0|0|0")
      
      If i = RecordCount Then
         m_flagLastRow = True
      End If
      
   Next i
      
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

Private Function CalTextHeight(ByVal textFormat As String, ByVal textCal As String) As Double
    mVSP.CalcTable = VSP_CalTable(textFormat, mVSP.PageWidth - mVSP.MarginLeft - mVSP.MarginRight, mCol(), VSP_NEW_LINE) & textCal
    CalTextHeight = mVSP.TextHei
End Function

Private Function CalPrintName() As Double
   Dim tmpstr As String
   Dim tmpFormat As String
   Dim nameHei As Double
   
   nameHei = CalTextHeight(FRMT_TABLE1, "|||||||" & VSP_NEW_LINE)
   
   tmpFormat = ">50|^10|^5|^10|25" & VSP_NEW_LINE
   
   tmpstr = "คณะกรรมการฯ เริ่มทำการตรวจสอบวันที่|" & m_AUDIT_START_DATE & "|ถึงวันที่|" & m_AUDIT_END_DATE & "|" & VSP_NEW_LINE
   nameHei = nameHei + CalTextHeight(tmpFormat, tmpstr)
      
   tmpFormat = ">40|^25|<35" & VSP_NEW_LINE
   
   tmpstr = "ลงชื่อ||ประธานกรรมการ" & VSP_NEW_LINE
   nameHei = nameHei + CalTextHeight(tmpFormat, tmpstr)
   If m_COMM1_NAME <> "" Then
      tmpstr = "|( " & m_COMM1_NAME & " )|" & VSP_NEW_LINE
   Else
      tmpstr = "(|" & m_COMM1_NAME & "|)" & VSP_NEW_LINE
   End If
   nameHei = nameHei + CalTextHeight(tmpFormat, tmpstr)
   tmpstr = "ตำแหน่ง|" & m_COMM1_POS & "|" & VSP_NEW_LINE
   nameHei = nameHei + CalTextHeight(tmpFormat, tmpstr)

   tmpstr = "ลงชื่อ||กรรมการ" & VSP_NEW_LINE
   nameHei = nameHei + CalTextHeight(tmpFormat, tmpstr)
   If m_COMM2_NAME <> "" Then
      tmpstr = "|( " & m_COMM2_NAME & " )|" & VSP_NEW_LINE
   Else
      tmpstr = "(|" & m_COMM2_NAME & "|)" & VSP_NEW_LINE
   End If
   nameHei = nameHei + CalTextHeight(tmpFormat, tmpstr)
   tmpstr = "ตำแหน่ง|" & m_COMM2_POS & "|" & VSP_NEW_LINE
   nameHei = nameHei + CalTextHeight(tmpFormat, tmpstr)

   tmpstr = "ลงชื่อ||กรรมการ" & VSP_NEW_LINE
   nameHei = nameHei + CalTextHeight(tmpFormat, tmpstr)
   If m_COMM3_NAME <> "" Then
      tmpstr = "|( " & m_COMM3_NAME & " )|" & VSP_NEW_LINE
   Else
      tmpstr = "(|" & m_COMM3_NAME & "|)" & VSP_NEW_LINE
   End If
   nameHei = nameHei + CalTextHeight(tmpFormat, tmpstr)
   tmpstr = "ตำแหน่ง|" & m_COMM3_POS & "|" & VSP_NEW_LINE
   nameHei = nameHei + CalTextHeight(tmpFormat, tmpstr)
   
   CalPrintName = nameHei
End Function

