VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR703"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const SCREEN_ID = "EMSR703"
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String
Private mCol() As Long
Private curY As Long
Private Const MODULE_NAME As String = "clsRptEMSR703"
Private Const FRMT_REPORT1 = "<100|" & VSP_NEW_LINE
Private Const FRMT_REPORT2 = "<60|<40" & VSP_NEW_LINE
Private Const FRMT_REPORT3 = "<60|<20|<20" & VSP_NEW_LINE
Private Const FRMT_DATA1 = "^20|<42|>12|>12|>14" & VSP_NEW_LINE
Private Const FRMT_TABLE1 = "^10|^21|^19" & VSP_NEW_LINE
Private Const FRMT_TABLE2 = "^10|^21|^6|^6|^7" & VSP_NEW_LINE

Private Type HeadReport
   H_part_type_name As String
   H_Make_code As String
   H_Make_name As String
   H_part_model As String
   H_part_name As String
   H_make_part_code As String
   H_part_size As String
   H_unit_name As String
   H_warehouse As String
   H_Seq As Long
End Type
Private mHead As HeadReport
Private mHalfPage As Long

Private mAgrd1 As CGrdArray
Private mAgrd2 As CGrdArray
Private mAgrd3 As CGrdArray

Private m_Org_ID As String
Private m_Org_Name As String
Private m_Org_Code As String
Private m_BUDGET_YEAR As String
Private m_PART_TYPE_ID As String
Private m_MAKE_ID As String
Private m_PART_ID As String
Private m_PAYMENT_PERIOD As String
Private m_BAL_FORWARD As Double
Private flagLastRec As Boolean

Private Const c_column1 = 25
Private Const INV_ID = 0
Private Const Org_ID = 1
Private Const Org_Code = 2
Private Const Org_Name = 3
Private Const PART_TYPE_ID = 4
Private Const PART_TYPE_CODE = 5
Private Const PART_TYPE_NAME = 6
Private Const PART_ID = 7
Private Const PART_CODE = 8
Private Const PART_NAME = 9
Private Const MAKE_ID = 10
Private Const make_code = 11
Private Const MAKE_NAME = 12
Private Const Warehouse = 13
Private Const TOT_STOCK = 14
Private Const UPPER_LIMIT = 15
Private Const LOWER_LIMIT = 16
Private Const PART_SIZE = 17
Private Const PART_MODEL = 18
Private Const UNIT_ID = 19
Private Const UNIT_CODE = 20
Private Const UNIT_SHORT_NAME = 21
Private Const UNIT_NAME = 22
Private Const COUNT_FOR = 23
Private Const COUNT_DET = 24


Private Const c_column2 = 2
Private Const PRICE = 0
Private Const BAL_FORWARD = 1

Private Const c_column3 = 8
Private Const INV_D_ID = 0
Private Const C_INV_ID = 1
Private Const c_Type = 2
Private Const TXN_DATE = 3
Private Const QUANTITY = 4
Private Const C_PRICE = 5
Private Const REF_DOC_NO = 6
Private Const REF_DESC = 7

Private Const Totalrow_per_Page = 30

Private mAgrdBF As CGrdArray
Private Const c_columnBF = 2
Private Const PriceBF = 0
Private Const QuantityBF = 1
Public Property Let c_ORG_CODE(pValue As String)
   m_Org_Code = pValue
End Property
Public Property Let c_ORG_NAME(pValue As String)
   m_Org_Name = pValue
End Property
Public Property Let C_PAYMENT_PERIOD(pValue As String)
   m_PAYMENT_PERIOD = pValue
End Property
Public Property Let C_ORG_ID(pValue As String)
   m_Org_ID = pValue
End Property
Public Property Let C_BUDGET_YEAR(pValue As String)
   m_BUDGET_YEAR = pValue
End Property

Public Property Let C_PART_TYPE_ID(pValue As String)
   m_PART_TYPE_ID = pValue
End Property
Public Property Let C_MAKE_ID(pValue As String)
   m_MAKE_ID = pValue
End Property
Public Property Let C_PART_ID(pValue As String)
   m_PART_ID = pValue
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
      If mVSP.SaveFile Then
        If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
      
      If flagLastRec = True Then mVSP.CancelPrintFile = False
      
   
      Call PrintFooter
      
      
      
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If


   
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim tbboder  As String
   tbboder = mVSP.TableBorder
   'Call printfooter
   
   
   Call PrintHeadReport
   Call PrintHeaderTable
      
   
   mVSP.TableBorder = tbboder
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_newpage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_newpage", gErrhandler.LastErrMsg
End Sub
Private Sub Class_Initialize()
On Error GoTo ErrHandle
   Set mAgrd1 = New CGrdArray
   Set mAgrd2 = New CGrdArray
   Set mAgrd3 = New CGrdArray
   Set mAgrdBF = New CGrdArray
   Call mAgrd1.Init(c_column1)
   Call mAgrd2.Init(c_column2)
   Call mAgrd3.Init(c_column3)
   Call mAgrdBF.Init(c_columnBF)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Set mAgrd1 = Nothing
   Set mAgrd2 = Nothing
   Set mAgrd3 = Nothing
   Set mAgrdBF = Nothing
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
Dim strprint  As String
Dim fn As String
   fn = mVSP.FontName
   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.FontSize = G_FONTSIZEBOTTOM
   mVSP.FontBold = G_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.currentX = XX
   mVSP.currentY = yy
   mVSP.FontName = fn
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
Dim i As Long
Dim tmpstr As String
Dim strFormat As String
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   With mVSP
      .FontName = G_FONTNAMETOP
      mVSP.TableBorder = tbNone
      .FontSize = 10
      .FontBold = False
      .TextAlign = taRightTop
      .Text = "พ. 2-03"
      .FreeLine
      
      .FontSize = 14
      .FontBold = False
      .TextAlign = taLeftTop
      .Text = "กรมทางหลวง"
      
      .FontBold = True
      .TextAlign = taCenterTop
      .Text = "บัตรคุมพัสดุ"
      
      .FontBold = True
      .TextAlign = taRightTop
      .Text = "ปีงบประมาณ " & m_BUDGET_YEAR & " งวด " & m_PAYMENT_PERIOD & Space(28)

      .FontSize = 10
      .FontBold = False
      .TextAlign = taRightTop
      .Text = "เริ่มใช้ ม.ค. 2538"
      .FreeLine
      
      
      .TextAlign = taCenterTop
      If gCurrBudgetEquipType = "F" Then
         tmpstr = "เงินทุนหมุนเวียน"
      ElseIf gCurrBudgetEquipType = "B" Then
         tmpstr = "เงินงบประมาณ"
      End If
      mHead.H_Seq = mHead.H_Seq + 1
      .FontSize = 14
      .FontBold = True
      .Text = tmpstr
      .FontSize = 10
      .FontBold = True
      .TextAlign = taRightTop
      .Text = " "
      .FreeLine
      .TableBorder = tbNone
      .FontSize = 12
      tmpstr = " ศูนย์เครื่องจักรกล " & m_Org_Code & ":" & m_Org_Name & "|" & "ยี่ห้อ " & mHead.H_Make_code & Space$(2) & mHead.H_Make_name & VSP_NEW_LINE ';"
      Call .AddTable(FRMT_REPORT2, "", tmpstr, mCol(), , , , , , True)
      
      tmpstr = "ประเภท " & mHead.H_part_type_name & "|รุ่น " & mHead.H_part_model & VSP_NEW_LINE
      Call .AddTable(FRMT_REPORT2, "", tmpstr, mCol(), , , , , , True)
      
      tmpstr = "ชื่อหรือชนิดวัสดุ " & mHead.H_part_name & "|หมายเลขพัสดุ " & mHead.H_make_part_code & VSP_NEW_LINE
      Call .AddTable(FRMT_REPORT2, "", tmpstr, mCol(), , , , , , True)
      
      tmpstr = "ขนาดหรือลักษณะ " & mHead.H_part_size & "|หน่วยที่นับ " & mHead.H_unit_name & VSP_NEW_LINE
      Call .AddTable(FRMT_REPORT2, "", tmpstr, mCol(), , , , , , True)
      
      tmpstr = "ที่เก็บ " & mHead.H_warehouse & "||" & VSP_NEW_LINE
      Call .AddTable(FRMT_REPORT2, "", tmpstr, mCol(), , , , , , True)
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
Dim mg As Long
Dim pPaperWidth As Long
Dim tmpstr As String
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   mVSP.MarginLeft = 600
   mVSP.MarginRight = 600
   pPaperWidth = mVSP.PageWidth - mVSP.MarginLeft - mVSP.MarginRight
   mVSP.TableBorder = tbColumns
   mVSP.FontSize = 10
   mVSP.FontBold = True
   
   curY = mVSP.currentY
   
   mg = mVSP.MarginRight
   
   mVSP.MarginRight = mVSP.MarginRight + (pPaperWidth / 2) + 50
   tmpstr = "||จำนวน" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_TABLE1, "", tmpstr, mCol(), , , , , , True)
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.PageWidth - mVSP.MarginRight, curY)
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(1), mVSP.currentY, mVSP.MarginLeft + mCol(2), mVSP.currentY)
   
   tmpstr = "วันที่|เลขที่เอกสาร|รับ|จ่าย|คงเหลือ" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_TABLE2, "", tmpstr, mCol(), , , , , , True)
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)
   
   mVSP.MarginRight = mg
   
   
     
   mVSP.currentY = curY
   
   mg = mVSP.MarginLeft
   
   mVSP.MarginLeft = mVSP.MarginLeft + (pPaperWidth / 2) + 50
   tmpstr = "||จำนวน" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_TABLE1, "", tmpstr, mCol(), , , , , , True)
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.PageWidth - mVSP.MarginRight, curY)
   Call mVSP.DrawLine(mVSP.MarginLeft + mCol(1), mVSP.currentY, mVSP.MarginLeft + mCol(2), mVSP.currentY)
   
   tmpstr = "วันที่|เลขที่เอกสาร|รับ|จ่าย|คงเหลือ" & VSP_NEW_LINE
   Call mVSP.AddTable(FRMT_TABLE2, "", tmpstr, mCol(), , , , , , True)
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)
   
   mVSP.MarginLeft = mg
   
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)
   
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
Dim j As Long
Dim k As Long
Dim pData() As String
Dim strprint As String
Dim pCF As Long
Dim pCD As Long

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
   If Not SASDAddVar(gSASc, pSASD, "MAKE_ID", m_MAKE_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "PART_ID", m_PART_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_ID", m_PART_TYPE_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "PAYMENT_PERIOD", m_PAYMENT_PERIOD) Then
      GoTo BEFORE_EXIT
   End If
   
'   rcode = gSASc.CallService("E7_RepEMSR703", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call MsgBox("SASD Call Service Error : " & gSASc.GetLastError)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E7_RepEMSR703", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
      GetData = True
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_INVALID_PRECONDITION Then
      'Call MsgBox(GetMsg(Load_Data_Fail, "ยังไม่มีการสรุปของปีงบประมาณนี้"), vbCritical, MSG_TITLE_CRITICAL)
      '15/03/2548
      Call MsgBox(GetMsg(Load_Data_Fail, "ยังไม่มีการสรุปของงวดก่อนหน้านี้"), vbCritical, MSG_TITLE_CRITICAL)
      '15/03/2548
      
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
      
   RecordCount = val(gSASc.SASDGetValue(rcode, "ROW_COUNT_1"))
   If RecordCount > 0 Then
      ReDim pData(0 To c_column1 - 1)
   End If
   For i = 0 To RecordCount - 1
   
      Call GetData_Record_Array(gSASc, rcode, pData, i, VAR_RECORD_1)
      Call mAgrd1.Add(pData)

   Next i
   
   For i = 1 To RecordCount
      pCF = pCF + val(mAgrd1.data(i, COUNT_FOR))
      pCD = pCD + val(mAgrd1.data(i, COUNT_DET))
   Next i
   ReDim pData(0 To c_column2 - 1)
   For i = 0 To pCF - 1
      Call GetData_Record_Array(gSASc, rcode, pData, i, VAR_RECORD_2)
      Call mAgrd2.Add(pData)
   Next i
   ReDim pData(0 To c_column3 - 1)
   For i = 0 To pCD - 1
      Call GetData_Record_Array(gSASc, rcode, pData, i, VAR_RECORD_3)
      Call mAgrd3.Add(pData)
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
Dim s_date As String
Dim i As Long
Dim j As Long
Dim jj As Long
Dim k As Long
Dim kk As Long
Dim n As Long
Dim seq As Long
Dim Row_Bal As Long
Dim pPaperWidth As Long
Dim mg As Long
Dim pCURY As Long
Dim Cnt_J As Long
Dim Cnt_K As Long
Dim TbHeigth As Double
Dim pData(0 To c_columnBF) As String
   mVSP.MarginLeft = 600
   mVSP.MarginRight = 600
   mVSP.MarginBottom = 700
   mVSP.MarginTop = 600
   mVSP.FontSize = 12
   mVSP.TableBorder = tbAll
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   pPaperWidth = mVSP.PageWidth - mVSP.MarginLeft - mVSP.MarginRight
   flagLastRec = False
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
      
   RecordCount = mAgrd1.ItemCount
   If RecordCount > 0 Then
      mHead.H_part_type_name = mAgrd1.data(1, PART_TYPE_NAME)
      mHead.H_Make_code = mAgrd1.data(1, make_code)
      mHead.H_Make_name = mAgrd1.data(1, MAKE_NAME)
      mHead.H_part_model = mAgrd1.data(1, PART_MODEL)
      mHead.H_part_name = mAgrd1.data(1, PART_NAME)
      mHead.H_make_part_code = mAgrd1.data(1, PART_CODE)
      mHead.H_part_size = mAgrd1.data(1, PART_SIZE)
      mHead.H_unit_name = mAgrd1.data(1, UNIT_NAME)
      mHead.H_warehouse = mAgrd1.data(1, Warehouse)
   End If
   mVSP.StartDoc
         'mHalfPage = 1
         For i = 1 To RecordCount
            mHalfPage = 1
            mHead.H_Seq = 0
            mAgrdBF.Clear
            Cnt_J = 0
            Cnt_K = 0
            TbHeigth = 0
            m_BAL_FORWARD = 0
            If i <> 1 Then
               mHead.H_part_type_name = mAgrd1.data(i, PART_TYPE_NAME)
               mHead.H_Make_code = mAgrd1.data(i, make_code)
               mHead.H_Make_name = mAgrd1.data(i, MAKE_NAME)
               mHead.H_part_model = mAgrd1.data(i, PART_MODEL)
               mHead.H_part_name = mAgrd1.data(i, PART_NAME)
               mHead.H_make_part_code = mAgrd1.data(i, PART_CODE)
               mHead.H_part_size = mAgrd1.data(i, PART_SIZE)
               mHead.H_unit_name = mAgrd1.data(i, UNIT_NAME)
               mHead.H_warehouse = mAgrd1.data(i, Warehouse)
               mVSP.NewPage
               m_BAL_FORWARD = 0   ' kam add  2/6/2547
            End If
            If m_PAYMENT_PERIOD = "12" Then
               s_date = "01/10/" & m_BUDGET_YEAR - 1
            Else
               s_date = "01/04/" & m_BUDGET_YEAR
            End If
         
            For j = 1 To val(mAgrd1.data(i, COUNT_FOR))
               Cnt_J = Cnt_J + 1
               jj = jj + 1
             If (TbHeigth + mVSP.currentY > mVSP.PageHeightBeforeNewPage) Then
                  If mHalfPage = 1 Then
                      mHalfPage = 2
                      TbHeigth = 0
                      mVSP.currentY = curY
                  ElseIf mHalfPage = 2 Then
                      mHalfPage = 1
                      TbHeigth = 0
                      mVSP.NewPage
                      m_BAL_FORWARD = 0
                  End If
             Else
                  TbHeigth = 0
             End If
               
               tmpstr = s_date & "|ยอดยกมา|||" & Format$(val(mAgrd2.data(jj, BAL_FORWARD)), "#,##0") & VSP_NEW_LINE
               '***************** kam add  2/6/2547 **************
               m_BAL_FORWARD = m_BAL_FORWARD + val(mAgrd2.data(jj, BAL_FORWARD))
               '**************************************************
               If mHalfPage = 1 Then
                  mg = mVSP.MarginRight
                  mVSP.MarginRight = mVSP.MarginRight + (pPaperWidth / 2) + 50
                  Call mVSP.AddTable(FRMT_DATA1, "", tmpstr, mCol(), , , , , False)
                  mVSP.MarginRight = mg
               ElseIf mHalfPage = 2 Then
                  mg = mVSP.MarginLeft
                  mVSP.MarginLeft = mVSP.MarginLeft + (pPaperWidth / 2) + 50
                  Call mVSP.AddTable(FRMT_DATA1, "", tmpstr, mCol(), , , , , False)
                  mVSP.MarginLeft = mg
               End If
            Next j
            
            For k = 1 To val(mAgrd1.data(i, COUNT_DET))
               Cnt_K = Cnt_K + 1
               kk = kk + 1

               Row_Bal = mAgrdBF.FindItem(PriceBF, val(mAgrd3.data(kk, C_PRICE)))
               If Row_Bal = 0 Then
                  pData(PriceBF) = val(mAgrd3.data(kk, C_PRICE))
                  '***************** kam add  2/6/2547 **************
                  If m_BAL_FORWARD <> 0 Then
                     pData(QuantityBF) = m_BAL_FORWARD
                  Else
                  '**************************************************
                     pData(QuantityBF) = "0"
                  End If
                  Call mAgrdBF.Add(pData)
                  Row_Bal = mAgrdBF.ItemCount
               End If

               tmpstr = ThaiDate(mAgrd3.data(kk, TXN_DATE)) & "|" & aPipe(mAgrd3.data(kk, REF_DOC_NO))
               tmpstr = tmpstr & mAddPrice(mAgrd3.data(kk, c_Type), mAgrd3.data(kk, QUANTITY), Row_Bal)
               If mHalfPage = 1 Then
                  mg = mVSP.MarginRight
                  mVSP.MarginRight = mVSP.MarginRight + (pPaperWidth / 2) + 50
                  Call CalTable(mVSP, mCol(), FRMT_DATA1, tmpstr, TbHeigth)
                  mVSP.MarginRight = mg
               ElseIf mHalfPage = 2 Then
                  mg = mVSP.MarginLeft
                  mVSP.MarginLeft = mVSP.MarginLeft + (pPaperWidth / 2) + 50
                  Call CalTable(mVSP, mCol(), FRMT_DATA1, tmpstr, TbHeigth)
                  mVSP.MarginLeft = mg
               End If
               If (TbHeigth + mVSP.currentY > mVSP.PageHeightBeforeNewPage) Then
                    If mHalfPage = 1 Then
                        mHalfPage = 2
                        TbHeigth = 0
                        mVSP.currentY = curY
                    ElseIf mHalfPage = 2 Then
                        mHalfPage = 1
                        TbHeigth = 0
                        mVSP.NewPage
                        m_BAL_FORWARD = 0
                    End If
               Else
                    TbHeigth = 0
               End If
               
               If mHalfPage = 1 Then
                  mg = mVSP.MarginRight
                  mVSP.MarginRight = mVSP.MarginRight + (pPaperWidth / 2) + 50
                  Call mVSP.AddTable_MAdj(FRMT_DATA1, tmpstr, mCol(), "0.99|0.9|0|0|0")
                  mVSP.MarginRight = mg
               ElseIf mHalfPage = 2 Then
                  mg = mVSP.MarginLeft
                  mVSP.MarginLeft = mVSP.MarginLeft + (pPaperWidth / 2) + 50
                  Call mVSP.AddTable_MAdj(FRMT_DATA1, tmpstr, mCol(), "0.99|0.9|0|0|0")
                  mVSP.MarginLeft = mg
               End If
            Next k
            
            If mHalfPage = 1 Then
              
              TbHeigth = 0
              Call CalTable(mVSP, mCol(), FRMT_DATA1, "||||", TbHeigth)
              
              Do While TbHeigth + mVSP.currentY < mVSP.PageHeightBeforeNewPage
                 
                TbHeigth = 0
                Call CalTable(mVSP, mCol(), FRMT_DATA1, "||||", TbHeigth)
                mg = mVSP.MarginRight
                mVSP.MarginRight = mVSP.MarginRight + (pPaperWidth / 2) + 50
                Call mVSP.AddTable(FRMT_DATA1, "", "||||", mCol(), , , , , False)
                mVSP.MarginRight = mg
                 
              Loop
              
              mHalfPage = 2
              TbHeigth = 0
              mVSP.currentY = curY
              
              Do While TbHeigth + mVSP.currentY < mVSP.PageHeightBeforeNewPage
                    
                TbHeigth = 0
                Call CalTable(mVSP, mCol(), FRMT_DATA1, "||||", TbHeigth)
                mg = mVSP.MarginLeft
                mVSP.MarginLeft = mVSP.MarginLeft + (pPaperWidth / 2) + 50
                Call mVSP.AddTable(FRMT_DATA1, "", "||||", mCol(), , , , , False)
                mVSP.MarginLeft = mg

              Loop
              TbHeigth = 0
              
            Else
             
              Do While TbHeigth + mVSP.currentY < mVSP.PageHeightBeforeNewPage
                    
                TbHeigth = 0
                Call CalTable(mVSP, mCol(), FRMT_DATA1, "||||", TbHeigth)
                mg = mVSP.MarginLeft
                mVSP.MarginLeft = mVSP.MarginLeft + (pPaperWidth / 2) + 50
                Call mVSP.AddTable(FRMT_DATA1, "", "||||", mCol(), , , , , False)
                mVSP.MarginLeft = mg

              Loop
              TbHeigth = 0
             
            End If
         Next i
         flagLastRec = True
   mVSP.EndDoc
      Call PrintOverlayPageNo(mVSP, 14900, 1150) 'Only For EMSR703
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
Private Function mAddPrice(pType As String, pQuantity As String, pRow_bal As Long) As String
   If pType = "1" Then
      mAddPrice = Format$(val(pQuantity), "#,##0") & "||"
      mAgrdBF.data(pRow_bal, QuantityBF) = val(mAgrdBF.data(pRow_bal, QuantityBF)) + pQuantity
      mAddPrice = mAddPrice & Format$(val(mAgrdBF.data(pRow_bal, QuantityBF)), "#,##0") & VSP_NEW_LINE
   ElseIf pType = "2" Then
      mAddPrice = "|" & Format$(val(pQuantity), "#,##0") & "|"
      mAgrdBF.data(pRow_bal, QuantityBF) = val(mAgrdBF.data(pRow_bal, QuantityBF)) - val(pQuantity)
      mAddPrice = mAddPrice & Format$(val(mAgrdBF.data(pRow_bal, QuantityBF)), "#,##0") & VSP_NEW_LINE
   Else
      mAddPrice = "||" & VSP_NEW_LINE
   End If
End Function
'Private Function mDateYMD2DMY(ByVal pYMD As String _
'                                                   , Optional ByVal isThai As Boolean = False _
'                                                   , Optional ByVal dayDelimeter1 As String = "/" _
'                                                   , Optional ByVal isClearOnInvlid As Boolean = True, Optional DateOnly As Boolean = False) As String
'On Error GoTo ErrHandle
'Dim s As String
'Dim data() As String
'
'   pYMD = Trim$(pYMD)
'
'   mDateYMD2DMY = IIf(isClearOnInvlid, "", pYMD)
'
'   data = Split(Left(pYMD, 10), "-")
'  If UBound(data) < 2 Then
'      data = Split(pYMD, "/")
'   End If
'   If UBound(data) < 2 Then Exit Function
'   If Not mDate_Validate(val(data(0)), val(data(1)), val(data(2))) Then Exit Function
'   If isThai Then
'      s = Format(data(2), "00") & dayDelimeter1 & Format(data(1), "00") & dayDelimeter1 & Format(val(data(0)) + 543, "0000")
'   Else
'      s = Format(data(2), "00") & dayDelimeter1 & Format(data(1), "00") & dayDelimeter1 & Format(data(0), "0000")
'   End If
'   If Not DateOnly Then
'      s = s & Mid(pYMD, 11)
'   End If
'   mDateYMD2DMY = s
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "DateYMD2DMY")
'   Err.Raise gErrhandler.LastErrNo, "DateYMD2DMY", gErrhandler.LastErrMsg
'End Function
'
'Private Function mDate_Validate(ByVal pYear As Long, ByVal pMonth As Long, ByVal pDay) As Boolean
'Dim d As Date
'   mDate_Validate = False
'   d = DateSerial(pYear, pMonth, pDay)
'   If year(d) <> pYear Or month(d) <> pMonth Or day(d) <> pDay Then Exit Function
'   mDate_Validate = True
'End Function


