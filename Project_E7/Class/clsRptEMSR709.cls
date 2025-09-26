VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR709"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const SCREEN_ID = "EMSR709"
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String
Private mCol() As Long
Private curY As Long
Private Const MODULE_NAME As String = "clsRptEMSR709"
Private Const FRMT_REPORT1 = "^100|" & VSP_NEW_LINE
Private Const FRMT_TABLE1 = "^10|^8|^8|^12|^12|^8|^15|^8|^10|^8" & VSP_NEW_LINE
Private Const FRMT_DATA = "^10|^8|^8|<12|<12|^8|^15|>8|>10|<8" & VSP_NEW_LINE
Private Const FRMT_TOTAL = ">73|>8|>10|<8" & VSP_NEW_LINE

Private mAgrd As CGrdArray
Private Const CONST_ADJ_Y = 100
Private Const c_MB_Footer = 700
Private Const c_MB_Data = 700
Private SumPetrol As Double
Private SumAmount As Double
Private m_BUDGET_TYPE As String
Private m_ORG_FULLADDRESS_FROM As String
Private m_ORG_FULLADDRESS_TO As String
Private m_ORG_FULLCODE_FROM As String
Private m_ORG_FULLCODE_TO As String
Private m_EQ_TYPE_CODE_FROM As String
Private m_EQ_TYPE_CODE_TO As String
Private m_DOC_DATE_FROM As String
Private m_DOC_DATE_TO As String
Private m_PAY_DATE_FROM As String
Private m_PAY_DATE_TO As String
Private m_STATUS As String

Private m_flagLastRow As Boolean

Private Const C_Column = 11
Private Const cPETROL_REQ_ID = 0
Private Const cOrg_FullCode = 1
Private Const cDoc_date = 2
Private Const cPAY_DATE = 3
Private Const cDOC_NO = 4
Private Const cF103_NO = 5
Private Const cF103_DATE = 6
Private Const cDoh_no = 7
Private Const cQTY = 8
Private Const cPRICE = 9
Private Const cSTATUS = 10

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

Public Property Let EQ_TYPE_CODE_FROM(pValue As String)
   m_EQ_TYPE_CODE_FROM = pValue
End Property

Public Property Let EQ_TYPE_CODE_TO(pValue As String)
   m_EQ_TYPE_CODE_TO = pValue
End Property

Public Property Let DOC_DATE_FROM(pValue As String)
   m_DOC_DATE_FROM = pValue
End Property

Public Property Let DOC_DATE_TO(pValue As String)
   m_DOC_DATE_TO = pValue
End Property

Public Property Let PAY_DATE_TO(pValue As String)
   m_PAY_DATE_TO = pValue
End Property

Public Property Let PAY_DATE_FROM(pValue As String)
   m_PAY_DATE_FROM = pValue
End Property

Public Property Let Status(pValue As String)
   m_STATUS = pValue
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
   mVSP.MarginBottom = c_MB_Footer
   mVSP.TableBorder = tbNone
   
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิดล่าง
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา

   If m_flagLastRow = True Then
'      Call mVSP.AddTable(FRMT_TABLE1, "", "||||||||||;", mCol())
      mVSP.TableBorder = tbAll
      tmpstr = "รวม|" & Format_Number(SumPetrol, 0, True) & "|" & Format_Number(SumAmount, 2, True) & "|" & VSP_NEW_LINE
      Call mVSP.AddTable(FRMT_TOTAL, "", tmpstr, mCol())
   End If
   mVSP.TableBorder = tbNone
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
Dim pcol() As Long
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim mb As Long
Dim strPrint  As String
Dim tmpstr As String
   tb = mVSP.TableBorder
   fz = mVSP.FontSize
   fb = mVSP.FontBold
   mb = mVSP.MarginBottom
   
'   If m_flagLastRow Then
'      If SumPetrol > 0 Then
'         tmpstr = "รวม|" & Format_Number(SumPetrol, 0, True) & "|" & Format_Number(SumAmount, 2, True) & "|;"
'         Call mVSP.AddTable(FRMT_TOTAL, "", tmpstr, mCol())
'      End If
'   End If
   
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
Dim pcol() As Long
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.FontName = G_FONTNAMETOP
   With mVSP
      .FontSize = 14
      .FontBold = True
'      .TextAlign = taCenterTop
'      .Text = "รายงานสรุปใบสั่งจ่ายน้ำมัน"
'            .StartTable
'         Call .AddTable(">10|^80|>10;", "", "|บัญชีรายการพัสดุคงเหลือประจำงวด เรียงตามประเภทพัสดุ|กรมทางหลวง;", pCOl)
'         Call .TableCell(10, tcFontSize, 1, 3)
'         Call .TableCell(False, tcFontBold, 1, 3)
'      .EndTable
'
      tmpstr = ""
      If m_ORG_FULLADDRESS_FROM <> "" Then
         tmpstr = "เงื่อนไข ศูนย์เครื่องจักรกล จาก " & m_ORG_FULLADDRESS_FROM & "   ถึง " & m_ORG_FULLADDRESS_TO
      End If
      'Call .AddTable(">10|^80|>10;", "", "|รายงานสรุปใบสั่งจ่ายน้ำมัน|;", pCOl)
      Call PrintHeaderGlobal(mVSP, "รายงานสรุปใบสั่งจ่ายน้ำมัน", "", "", 14, , , , , tmpstr)
'      .FreeLine
'      .FontSize = 10
'      .FontBold = False
'      .TextAlign = taRightTop
'      .Text = "กรมทางหลวง"
      
'      .FontSize = 14
'      .FontBold = True
'      .TextAlign = taCenterTop
'      If gCurrBudgetEquipType = "F" Then
'         .Text = "เงินทุนหมุนเวียน"
'      ElseIf gCurrBudgetEquipType = "B" Then
'         .Text = "เงินงบประมาณ"
'      End If
      
'      .FontSize = 12
'      .FontBold = False
'      .TextAlign = taRightTop
'      .Text = " "
'
'      .FreeLine
'
'      .FontSize = 12
'      .FontBold = False
'      .TextAlign = taLeftTop
'
'      '16/11/2547
'      If m_ORG_FULLADDRESS_FROM <> "" Then
'         .Text = "เงื่อนไข ศูนย์เครื่องจักรกล จาก " & m_ORG_FULLADDRESS_FROM & "   ถึง " & m_ORG_FULLADDRESS_TO
'      End If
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
   tmpstr = "ศูนย์เครื่องจักรกล|วันที่เอกสาร|วันที่จ่าย|เลขที่เอกสาร|เลขที่ พ.1-03|วันที่ พ.1-03|หมายเลขเครื่องจักรกล|จำนวนน้ำมัน|จำนวนเงิน|สถานะ" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_TABLE1, "", tmpstr, mCol(), , , , , False)
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(3), mVSP.currentY, mVSP.MarginLeft + mCol(5), mVSP.currentY) 'เส้นปิดบน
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
Dim pMsg As String
Dim pMsgDetail As String

   GetData = False

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_FROM", m_ORG_FULLCODE_FROM) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_TO", m_ORG_FULLCODE_TO) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_FROM", m_EQ_TYPE_CODE_FROM) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", m_EQ_TYPE_CODE_TO) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_FROM", m_DOC_DATE_FROM) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_TO", m_DOC_DATE_TO) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "PAY_DATE_FROM", m_PAY_DATE_FROM) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "PAY_DATE_TO", m_PAY_DATE_TO) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "STATUS", m_STATUS) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E7_RepEMSR709", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   pMsg = gSASc.SASDGetValue(rcode, RET_MSG)
   pMsgDetail = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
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
   mVSP.Orientation = orLandscape
   mVSP.MarginLeft = 600
   mVSP.MarginRight = 600
   mVSP.MarginBottom = c_MB_Data
   mVSP.MarginTop = 600
   mVSP.FontSize = 12
   mVSP.TableBorder = tbColumns
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
   m_flagLastRow = False
   RecordCount = mAgrd.ItemCount
   
   mVSP.StartDoc
   seq = 0
   SumPetrol = 0
   SumAmount = 0
      For i = 1 To RecordCount
         tmpstr = ""
         
''Org_FullCode
         If Trim(mAgrd.data(i, cOrg_FullCode)) <> "" Then
            tmpstr = aPipe(Format_OrgAddress(Trim(mAgrd.data(i, cOrg_FullCode))))
         Else
            tmpstr = aPipe(Trim(mAgrd.data(i, cOrg_FullCode)))
         End If
         
 ''doc_date
         If Trim(mAgrd.data(i, cDoc_date)) <> "" Then
            tmpstr = tmpstr & aPipe(ThaiDate(Trim(mAgrd.data(i, cDoc_date))))
         Else
            tmpstr = tmpstr & aPipe(Trim(mAgrd.data(i, cDoc_date)))
         End If
         
 ''PAY_DATE
         If Trim(mAgrd.data(i, cPAY_DATE)) <> "" Then
            tmpstr = tmpstr & aPipe(ThaiDate(Trim(mAgrd.data(i, cPAY_DATE))))
         Else
            tmpstr = tmpstr & aPipe(Trim(mAgrd.data(i, cPAY_DATE)))
         End If
         
         tmpstr = tmpstr & aPipe(Trim(mAgrd.data(i, cDOC_NO)))
         tmpstr = tmpstr & aPipe(Trim(mAgrd.data(i, cF103_NO)))
         
 ''F103_DATE
         If Trim(mAgrd.data(i, cF103_DATE)) <> "" Then
            tmpstr = tmpstr & aPipe(ThaiDate(Trim(mAgrd.data(i, cF103_DATE))))
         Else
            tmpstr = tmpstr & aPipe(Trim(mAgrd.data(i, cF103_DATE)))
         End If
         
 ''doh_no
         If Trim(mAgrd.data(i, cDoh_no)) <> "" Then
            tmpstr = tmpstr & aPipe(Format_Machine(Trim(mAgrd.data(i, cDoh_no))))
         Else
            tmpstr = tmpstr & aPipe(Trim(mAgrd.data(i, cDoh_no)))
         End If
         
         tmpstr = tmpstr & aPipe(Format_Number(Trim(mAgrd.data(i, cQTY)), 0, True))
         tmpstr = tmpstr & aPipe(Format_Number(Trim(mAgrd.data(i, cPRICE)), 2, True))
         tmpstr = tmpstr & aPipe(Trim(mAgrd.data(i, cSTATUS))) & VSP_NEW_LINE
         
         SumPetrol = SumPetrol + val(Trim(mAgrd.data(i, cQTY)))
         SumAmount = SumAmount + val(Trim(mAgrd.data(i, cPRICE)))
         
         Call mVSP.AddTable(FRMT_DATA, "", tmpstr, mCol())

         If i = RecordCount Then
            m_flagLastRow = True
         End If

      Next i
      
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
