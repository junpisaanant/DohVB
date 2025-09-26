VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSRA09"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const SCREEN_ID = "EMSRA09"
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mCol() As Long
Private curY As Long

Private Const MODULE_NAME As String = "clsRptEMSRA09"

Private Const FRMT_REPORT1 = "^100|;"
Private Const FRMT_TABLE1 = "^4|^12|^5|^7|^16  |^37              |^11|^8;"
Private Const FRMT_TABLE2 = "^4|^12|^5|^7|^8|^8|^5|^5|^6|^6|^7|^8|^11|^8;"
Private Const FRMT_DATA = "  ^4|<12|>5|<7|>8|>8|>5|>5|>6|>6|>7|>8|^11|^8;"

Private mCArray As CgrdArray

Private Const CONST_ADJ_Y = 100
Private Const c_MB_Footer = 700
Private Const c_MB_Data = 3200

Dim mCommittee1Name As String
Dim mCommittee2Name As String
Dim mCommittee3Name As String

Dim mCommittee1Pos As String
Dim mCommittee2Pos As String
Dim mCommittee3Pos As String

Dim mOrgID As String
Dim mOrgCode As String
Dim mOrgSubCode As String
Dim mOrgName As String

Private Enum GCOL

   C_ORDER = 0
   C_OFFICE_MAT_TYPE_CODE
   C_OFFICE_MAT_TYPE_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   
   C_REMAIN_QTY
   C_UNIT_PRICE
   C_TOT_PRICE
   
   C_UNIT_SHORT_NAME
   
   C_STATUS_A
   C_STATUS_B
   C_STATUS_C
   C_STATUS_D
   C_STATUS_E
   C_STATUS_F
   C_REMARK
   
   C_OFFICE_MAT_TYPE_ID

   C_COUNT
   
End Enum

Private mReportOrgID As String
Private mBudgetYear As String
Private mOfficeMatTypeID As String
Private mReportName As String

Private mFlagLastRow As Boolean

Private mAuditStartDate As String
Private mAuditEndDate As String

Public Property Let P_ORG_ID(pValue As String)
   mOrgID = pValue
End Property

Public Property Let P_REPORT_ORG_ID(pValue As String)
   mReportOrgID = pValue
End Property

Public Property Let P_BUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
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

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      mb = .MarginBottom
      
      If .SaveFile Then
        If Not .CancelPrintFile Then .CancelPrintFile = True
      End If
     
      .FontBold = False
      .FontSize = 12
      .MarginBottom = c_MB_Footer
      .TableBorder = tbNone
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'เส้นปิดล่าง
      Call .DrawLine(.MarginLeft, curY, .MarginLeft, .currentY)  'ปิดซ้าย
      Call .DrawLine(.PageWidth - .MarginRight, curY, .PageWidth - .MarginRight, .currentY)  'ปิดขวา
   
      If mFlagLastRow = True Then
      
      .FreeLine
      
         Call .AddTable(FRMT_TABLE1, "", "|||||||;", mCol())
         
         tmpFormat = ">50|^10|^5|^10|25;"
            
         tmpstr = "คณะกรรมการฯ เริ่มทำการตรวจสอบวันที่|" & ThaiDate(mAuditStartDate) & "|ถึงวันที่|" & ThaiDate(mAuditEndDate) & "|;"
         Call .AddTable(tmpFormat, "", tmpstr, mCol(), , , , , , True)
         
         .penStyle = psDot
         y1 = .currentY
         .currentY = .currentY - CONST_ADJ_Y
         Call DrawLineHorizonSpecial(mVSP, mCol(), tmpFormat, 2, 2)
         Call DrawLineHorizonSpecial(mVSP, mCol(), tmpFormat, 4, 4)
         
         .currentY = y1
         .penStyle = psSolid
      
      .FreeLine
      
         tmpFormat = ">42|^21|<37;"
         tmpstr = "ลงชื่อ||ประธานกรรมการ;"
         Call .AddTable(tmpFormat, "", tmpstr, mCol(), , , , , , True)
         
         
         .penStyle = psDot
         y1 = .currentY
         .currentY = .currentY - CONST_ADJ_Y
         Call DrawLineHorizonSpecial(mVSP, mCol(), tmpFormat, 2, 2)
         
         
         .currentY = y1
         .penStyle = psSolid
         If mCommittee1Name <> "" Then
            tmpstr = "|( " & mCommittee1Name & " )|;"
         Else
            tmpstr = "(|" & mCommittee1Name & "|);"
         End If
         Call .AddTable_MAdj(tmpFormat, tmpstr, mCol(), "0|0.9|0")
         

         tmpstr = "ตำแหน่ง|" & mCommittee1Pos & "|;"
         Call .AddTable_MAdj(tmpFormat, tmpstr, mCol(), "0|0.9|0")
         
         .FreeLine
   
         tmpstr = "ลงชื่อ||กรรมการ;"
         Call .AddTable(tmpFormat, "", tmpstr, mCol(), , , , , , True)
         
         
         .penStyle = psDot
         y1 = .currentY
         .currentY = .currentY - CONST_ADJ_Y
         Call DrawLineHorizonSpecial(mVSP, mCol(), tmpFormat, 2, 2)
         
         
         .currentY = y1
         .penStyle = psSolid
         If mCommittee2Name <> "" Then
            tmpstr = "|( " & mCommittee2Name & " )|;"
         Else
            tmpstr = "(|" & mCommittee2Name & "|);"
         End If
         Call .AddTable_MAdj(tmpFormat, tmpstr, mCol(), "0|0.9|0")
         
         
         tmpstr = "ตำแหน่ง|" & mCommittee2Pos & "|;"
         Call .AddTable_MAdj(tmpFormat, tmpstr, mCol(), "0|0.9|0")
   
         .FreeLine
   
         tmpstr = "ลงชื่อ||กรรมการ;"
         Call .AddTable(tmpFormat, "", tmpstr, mCol(), , , , , , True)
         
         
         .penStyle = psDot
         y1 = .currentY
         .currentY = .currentY - CONST_ADJ_Y
         Call DrawLineHorizonSpecial(mVSP, mCol(), tmpFormat, 2, 2)
         
         
         .currentY = y1
         .penStyle = psSolid
         If mCommittee3Name <> "" Then
            tmpstr = "|( " & mCommittee3Name & " )|;"
         Else
            tmpstr = "(|" & mCommittee3Name & "|);"
         End If
         Call .AddTable_MAdj(tmpFormat, tmpstr, mCol(), "0|0.9|0")
         
         
         tmpstr = "ตำแหน่ง|" & mCommittee3Pos & "|;"
         Call .AddTable_MAdj(tmpFormat, tmpstr, mCol(), "0|0.9|0")
         
      End If
      
      .MarginBottom = mb
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb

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
   Call mCArray.init(C_COUNT)
   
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
Dim pcol() As Long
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
Dim tmpstr As String
Dim tmpstr2 As String
Dim pcol() As Long

   With mVSP
   
      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      .FontName = G_FONTNAMETOP
   
      tmpstr = "เงินทุนหมุนเวียน"

      .TableBorder = tbNone
      .FontSize = 14
      .FontBold = True
      
      .StartTable
      
         Call .AddTable(">10|^80|>10;", "", "|บัญชีตรวจสอบพัสดุคงคลังประจำปีงบประมาณ " & mBudgetYear & "|กรมทางหลวง;", pcol)
         Call .TableCell(10, tcFontSize, 1, 3)
         Call .TableCell(False, tcFontBold, 1, 3)
         
      .EndTable
      
      Call .AddTable(">10|^80|<10;", "", "|" & tmpstr & "|", pcol)
      
      .FontSize = 14
      .FontBold = True
      .TextAlign = taCenterTop

      If mOrgCode = "" Then
         .Text = "ศูนย์เครื่องจักรกล " & mOrgName & "   รหัส " & gUser.Org_Code
      Else
         .Text = "ศูนย์เครื่องจักรกล " & mOrgName & "   รหัส " & mOrgCode
      End If
       
      .FreeLine
               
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
Dim tmpstr As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbColumns
      .FontSize = 12
      .FontBold = False
      
      curY = .currentY
      Call .DrawLine(.MarginLeft, curY, .PageWidth - .MarginRight, curY)  'เส้นปิดบน
      
      tmpstr = "ลำ||จำนวน|หน่วย|ราคา|สภาพ|ความเห็น|;"
      Call .AddTable(FRMT_TABLE1, "", tmpstr, mCol(), , , , , False)
      Call .DrawLine(.MarginLeft + mCol(3), .currentY, .MarginLeft + mCol(5), .currentY) 'เส้นปิดบน
      
      tmpstr = "ดับ|ประเภทและชื่อวัสดุ|คงเหลือ|นับ|ต่อหน่วย|รวม|ดี|ชำรุด|เสื่อม|สูญไป|เก็บไว้นานไม่|หมดความจำเป็น|ของคณะ|รหัส;"
      Call .AddTable(FRMT_TABLE2, "", tmpstr, mCol(), , , , , False)
      
      tmpstr = "ที่||||||||คุณภาพ||นำไปใช้งาน|ต้องใช้ในราชการ|กรรมการฯ|พัสดุ;"
      Call .AddTable(FRMT_TABLE2, "", tmpstr, mCol(), , , , , False)
      
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'เส้นปิดล่าง
      Call .DrawLine(.MarginLeft, curY, .MarginLeft, .currentY)  'ปิดซ้าย
      Call .DrawLine(.PageWidth - .MarginRight, curY, .PageWidth - .MarginRight, .currentY)  'ปิดขวา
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

Private Function GetData(Optional lngErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long

Dim pData() As String
Dim i As Long
Dim Rowcount As Long
Dim cls As clsPipeData

   GetData = False
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REPORT_ORG_ID", mReportOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_ID", mOfficeMatTypeID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E10_RepEMSRA09", lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngErrCode) Then GoTo BEFORE_EXIT
   
   mOrgCode = SASDGetValue(gSaSc, lngSout, "ORG_CODE")
   mOrgSubCode = SASDGetValue(gSaSc, lngSout, "ORG_SUBCODE")
   mOrgName = SASDGetValue(gSaSc, lngSout, "ORG_NAME")
   mBudgetYear = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   mAuditStartDate = SASDGetValue(gSaSc, lngSout, "AUDIT_START_DATE")
   mAuditEndDate = SASDGetValue(gSaSc, lngSout, "AUDIT_END_DATE")
      
   mCommittee1Name = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_NAME")
   mCommittee1Pos = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_POS")
   mCommittee2Name = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_NAME")
   mCommittee2Pos = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_POS")
   mCommittee3Name = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_NAME")
   mCommittee3Pos = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_POS")

   Rowcount = val(gSaSc.SASDGetValue(lngSout, ROW_COUNT))
   
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
   
      Call .init(gSaSc, ColumnPipe, Rowcount, GCOL.C_COUNT, lngSout)
      
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      
      Call .SetValue(GCOL.C_REMAIN_QTY, "REMAIN_QTY")
      
      Call .SetValue(GCOL.C_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(GCOL.C_TOT_PRICE, "TOT_PRICE")
      
      Call .SetValue(GCOL.C_STATUS_A, "STATUS_A")
      Call .SetValue(GCOL.C_STATUS_B, "STATUS_B")
      Call .SetValue(GCOL.C_STATUS_C, "STATUS_C")
      Call .SetValue(GCOL.C_STATUS_D, "STATUS_D")
      Call .SetValue(GCOL.C_STATUS_E, "STATUS_E")
      Call .SetValue(GCOL.C_STATUS_F, "STATUS_F")
      
      Call .SetValue(GCOL.C_REMARK, "REMARK")
      
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
      
      For i = 0 To Rowcount - 1
      
         pData(GCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_CODE)
         pData(GCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_NAME)
         pData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         pData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         
         pData(GCOL.C_REMAIN_QTY) = .GetValue(GCOL.C_REMAIN_QTY)
         
         pData(GCOL.C_UNIT_PRICE) = .GetValue(GCOL.C_UNIT_PRICE)
         pData(GCOL.C_TOT_PRICE) = .GetValue(GCOL.C_TOT_PRICE)
         
         pData(GCOL.C_STATUS_A) = .GetValue(GCOL.C_STATUS_A)
         pData(GCOL.C_STATUS_B) = .GetValue(GCOL.C_STATUS_B)
         pData(GCOL.C_STATUS_C) = .GetValue(GCOL.C_STATUS_C)
         pData(GCOL.C_STATUS_D) = .GetValue(GCOL.C_STATUS_D)
         pData(GCOL.C_STATUS_E) = .GetValue(GCOL.C_STATUS_E)
         pData(GCOL.C_STATUS_F) = .GetValue(GCOL.C_STATUS_F)
         pData(GCOL.C_REMARK) = .GetValue(GCOL.C_REMARK)
         
         pData(GCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_ID)
         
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

Private Function CalCommittee() As Double
On Error GoTo ErrHandle
Dim TbHeigth As Double

   CalCommittee = 0

   With mVSP
   
      Call CalTable(mVSP, mCol(), "<100|;", "|", TbHeigth)
      Call CalTable(mVSP, mCol(), "<100|;", "วันที่|", TbHeigth)
      
      Call CalTable(mVSP, mCol(), "<100|;", "|", TbHeigth)
      Call CalTable(mVSP, mCol(), "<100|;", "ลงชื่อ|", TbHeigth)
      Call CalTable(mVSP, mCol(), "<100|;", "()|", TbHeigth)
      Call CalTable(mVSP, mCol(), "<100|;", "()|", TbHeigth)
      
      Call CalTable(mVSP, mCol(), "<100|;", "|", TbHeigth)
      Call CalTable(mVSP, mCol(), "<100|;", "ลงชื่อ|", TbHeigth)
      Call CalTable(mVSP, mCol(), "<100|;", "()|", TbHeigth)
      Call CalTable(mVSP, mCol(), "<100|;", "()|", TbHeigth)
      
      Call CalTable(mVSP, mCol(), "<100|;", "|", TbHeigth)
      Call CalTable(mVSP, mCol(), "<100|;", "ลงชื่อ|", TbHeigth)
      Call CalTable(mVSP, mCol(), "<100|;", "()|", TbHeigth)
      Call CalTable(mVSP, mCol(), "<100|;", "()|", TbHeigth)
   
   End With

   CalCommittee = TbHeigth

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalCommittee")
   Err.Raise gErrhandler.LastErrNo, "CalCommittee", gErrhandler.LastErrMsg
End Function

Public Function ShowData(Optional ByRef pErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim RecordCount As Long

Dim strPrint As String

Dim i As Long
Dim seq As Long

Dim m_flagLastRow As Boolean

Dim sNowTypeId As String
Dim sNextTypeId As String

Dim CommitteeHeigth As Double
Dim RecordHeigth As Double

ShowData = False

   With mVSP

      .Orientation = orLandscape
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      .FontSize = 12
      .TableBorder = tbColumns
      
      Call GetData(pErrCode)

      m_flagLastRow = False

      RecordCount = mCArray.ItemCount

      .StartDoc

         CommitteeHeigth = CalCommittee()

         For i = 1 To RecordCount
            sNowTypeId = mCArray.data(i, C_OFFICE_MAT_TYPE_ID)

            If Not sNextTypeId = sNowTypeId Then
               strPrint = "|" & mCArray.data(i, C_OFFICE_MAT_TYPE_NAME) & "||||||||||||;"
               
               .FontBold = True
               Call .AddTable(FRMT_DATA, "", strPrint, mCol())
               .FontBold = False
               
               sNextTypeId = sNowTypeId
               seq = 0
            End If
                        
            strPrint = seq + 1 _
                     & "|" & mCArray(i, C_OFFICE_MAT_NAME) _
                     & "|" & Format_Number(mCArray(i, C_REMAIN_QTY), 0) _
                     & "|" & mCArray(i, C_UNIT_SHORT_NAME) _
                     & "|" & Format_Number(mCArray(i, C_UNIT_PRICE)) _
                     & "|" & Format_Number(mCArray(i, C_TOT_PRICE)) _
                     & "|" & IIf(mCArray(i, C_STATUS_A) = "0", "", Format_Number(mCArray(i, C_STATUS_A), 0)) _
                     & "|" & IIf(mCArray(i, C_STATUS_B) = "0", "", Format_Number(mCArray(i, C_STATUS_B), 0)) _
                     & "|" & IIf(mCArray(i, C_STATUS_C) = "0", "", Format_Number(mCArray(i, C_STATUS_C), 0)) _
                     & "|" & IIf(mCArray(i, C_STATUS_D) = "0", "", Format_Number(mCArray(i, C_STATUS_D), 0)) _
                     & "|" & IIf(mCArray(i, C_STATUS_E) = "0", "", Format_Number(mCArray(i, C_STATUS_E), 0)) _
                     & "|" & IIf(mCArray(i, C_STATUS_F) = "0", "", Format_Number(mCArray(i, C_STATUS_F), 0)) _
                     & "|" & mCArray(i, C_REMARK) _
                     & "|" & mCArray(i, C_OFFICE_MAT_CODE)
            
            RecordHeigth = 0
            Call CalTable(mVSP, mCol(), FRMT_DATA, strPrint, RecordHeigth)
            
            If i = RecordCount Then
               If (CommitteeHeigth + .currentY) > (.PageHeight - G_MARGINBOTTOM) Then
                  .NewPage
               End If
            End If
            
            Call .AddTable_MAdj(FRMT_DATA, strPrint, mCol(), "|0.925|||||||||||0.925|0.875")
            
            seq = seq + 1
            If i = RecordCount Then
               mFlagLastRow = True
            End If

         Next i
      .EndDoc

   End With

   Call PrintOverlayPageNo(mVSP, , 1000)

ShowData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function
