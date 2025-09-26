VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCS427"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "clsRptACCS427"

Private Const HEAD_FORMAT_1 As String = "^38|^69|^122|^134|^100|^40|^45|^45|^55|^61|^55|^85;"
Private Const BODY_FORMAT_1 As String = "^38|<69|<122|^134|<100|^40|^45|^45|^55|^61|^55|<85;"
Private Const BODY_FORMAT_2 As String = "^38|              <!425|^!40|^!45|^!45|^!55|^!61|^!55|<!85;"
Private Const SIGN_FORMAT_1 As String = "^172|>290|^120|<84|^120|<84;"
Private Const SIGN_FORMAT_2 As String = "<172|>290|    ^204|<120|<84;"

Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mReportName As String

Private mCol() As Long
Private curY As Long
Private mCondition As String
Private mCArray As CgrdArray

Private Const CONST_ADJ_Y As Double = 90

Private Enum DrawMultiLineDirection
   dldDown = 0
   dldUp
End Enum

Private Enum TCOL
   C_ORDER_NO = 0
   C_OFF_EQ_MAKE_NAME
   C_ASSET_OFF_EQ_NAME
   C_OFF_EQ_NO
   C_OFF_EQ_SERIAL_NO
   
   C_STATUS_A 'สภาพดี
   C_STATUS_B 'ชำรุด
   C_STATUS_C 'เสื่อมคุณภาพ
   C_STATUS_D 'สูญไป
   C_STATUS_E 'เก็บไว้นาน ไม่นำไปใช้
   C_STATUS_F 'หมดความจำเป็น
   
   C_REMARK
   
   'Hidden Column
   C_OFF_EQ_AUDIT_D_ID
   C_OFF_EQ_TYPE_ID
   C_OFF_EQ_TYPE_CODE
   C_OFF_EQ_TYPE_NAME
   C_ASSET_OFF_EQ_ID
   C_ASSET_OFF_EQ_CODE
   C_OFF_EQ_ID
   C_OFF_EQ_PROPERTY
   C_OFF_EQ_MODEL
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME
   C_OFF_EQ_MAKE_ID
   C_OFF_EQ_MAKE_CODE
   C_PRICE
   
   C_COUNT
End Enum

Private mOffEqAuditId As String
Private mBudgetYear As String
Private mOrgName As String
Private mSubOrgName As String
Private m_strAuditStartDate As String
Private m_strAuditEndDate As String
Private m_strCommitteeName1 As String
Private m_strCommitteeName2 As String
Private m_strCommitteeName3 As String
Private m_strCommitteePos1 As String
Private m_strCommitteePos2 As String
Private m_strCommitteePos3 As String

Public Property Let SubOrgName(ByVal strValue As String)
   mSubOrgName = strValue
End Property

Public Property Let OrgName(ByVal strValue As String)
   mOrgName = strValue
End Property

Public Property Let BudgetYear(ByVal strValue As String)
   mBudgetYear = strValue
End Property

Public Property Let OffEqAuditID(ByVal pValue As String)
   mOffEqAuditId = pValue
End Property

Public Property Set SetVsp(RHS As SVSP)
   Set mvsp = RHS
End Property

Public Property Get GetVSP() As SVSP
   Set GetVSP = mvsp
End Property

Public Function CountItem(marr As CgrdArray, pcol As Long, pData As String)
   On Error GoTo ErrHandle
   Dim i As Long
   Dim FoundItem As Long

   For i = 1 To marr.ItemCount
      If marr(i, pcol) = pData Then
         FoundItem = FoundItem + 1
      End If
   Next i
   
   CountItem = FoundItem

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CountItem")
   Err.Raise gErrhandler.LastErrNo, "CountItem", gErrhandler.LastErrMsg
End Function

Public Function ShowData() As Boolean
   On Error GoTo ErrHandle
   Dim RecordCount As Long

   Dim strprint As String
   Dim strFormat As String
   Dim Cal1Row As Double
   
   Dim tb As Long

   Dim SummmaryStatus(TCOL.C_STATUS_A To TCOL.C_STATUS_F) As Long

   Dim i As Long, j As Long
   
   With mvsp

      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 1
      .TableBorder = tbAll
   
      If Not GetData Then
         GoTo BEFORE_EXIT
      End If
   
      RecordCount = mCArray.ItemCount
      
      .StartDoc
      
      For i = 1 To RecordCount
         
         strprint = ConvertToRowPipe(mCArray.RowData(i), TCOL.C_ORDER_NO, TCOL.C_REMARK) & ";"
            
         For j = TCOL.C_STATUS_A To TCOL.C_STATUS_F
            SummmaryStatus(j) = SummmaryStatus(j) + val(IIf(mCArray(i, j) = "/", 1, 0))
         Next j
            
         If i = RecordCount Then
            If Not IsPrintSign(mvsp) Then .NewPage
         End If
            
         Call .AddTable_MAdj(BODY_FORMAT_1, strprint, mCol(), "||0.80|||||||||")

      Next i
      
      tb = .TableBorder
      .TableBorder = tbNone
      
      strprint = "|รวมทั้งสิ้น " & FormatNumberEx(RecordCount, 0) & " รายการ"
      For j = TCOL.C_STATUS_A To TCOL.C_STATUS_F
         strprint = strprint & "|" & IIf(SummmaryStatus(j) = 0, "", SummmaryStatus(j))
      Next j
      
      strprint = strprint & "|;"
      
      Call .AddTable_MAdj(BODY_FORMAT_2, strprint, mCol(), "")
      Call DrawLineHorizonSpecial(mvsp, mCol(), BODY_FORMAT_2, 3, 9)
      
      .TableBorder = tb
      
      Call PrintRemarkV2(strFormat)
      Call CalTable(mvsp, mCol(), "<100|;", "|", Cal1Row)
      Call PrintSign
         
      .EndDoc
   
   End With
   
   ShowData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function

Private Function ConvertToRowPipe(arr() As Variant, col1 As Long, col2 As Long) As String
   On Error GoTo ErrHandle
   Dim pipe As String
   Dim newArr() As String
   Dim L As Long

   ReDim newArr(col1 To col2) As String

   For L = col1 To col2
      newArr(L) = arr(L)
   Next L
   
   ConvertToRowPipe = Join$(newArr, "|")
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConvertToRowPipe")
   Err.Raise gErrhandler.LastErrNo, "ConvertToRowPipe", gErrhandler.LastErrMsg
End Function

Private Function GetData(Optional errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String

   Dim pData() As String
   Dim i As Long
   Dim lngRowCount As Long
   Dim cls As clsPipeData

   GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.init(TCOL.C_COUNT)
   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "A") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_AUDIT_ID", mOffEqAuditId) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A4_GetOffEqAudit", lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   m_strAuditStartDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "AUDIT_DATE_FROM"))
   m_strAuditEndDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "AUDIT_DATE_TO"))
   
   m_strCommitteeName1 = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_NAME")
   m_strCommitteeName2 = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_NAME")
   m_strCommitteeName3 = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_NAME")
   m_strCommitteePos1 = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_POS")
   m_strCommitteePos2 = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_POS")
   m_strCommitteePos3 = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_POS")
   
   ReDim pData(0 To TCOL.C_COUNT) As String
   Set cls = New clsPipeData
   With cls
      
      Call .init(gSaSc, ColumnPipe, lngRowCount, TCOL.C_COUNT, lngSout)
      
      Call .SetValue(TCOL.C_OFF_EQ_AUDIT_D_ID, "OFF_EQ_AUDIT_D_ID")
      Call .SetValue(TCOL.C_OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
      Call .SetValue(TCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
      Call .SetValue(TCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
      Call .SetValue(TCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
      Call .SetValue(TCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
      Call .SetValue(TCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
      Call .SetValue(TCOL.C_OFF_EQ_ID, "OFF_EQ_ID")
      Call .SetValue(TCOL.C_OFF_EQ_NO, "OFF_EQ_NO")
      Call .SetValue(TCOL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
      Call .SetValue(TCOL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
      Call .SetValue(TCOL.C_OFF_EQ_SERIAL_NO, "OFF_EQ_SERIAL_NO")
      Call .SetValue(TCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(TCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(TCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(TCOL.C_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
      Call .SetValue(TCOL.C_OFF_EQ_MAKE_CODE, "OFF_EQ_MAKE_CODE")
      Call .SetValue(TCOL.C_OFF_EQ_MAKE_NAME, "OFF_EQ_MAKE_NAME")
      Call .SetValue(TCOL.C_PRICE, "PRICE")
      Call .SetValue(TCOL.C_STATUS_A, "STATUS_A")
      Call .SetValue(TCOL.C_STATUS_B, "STATUS_B")
      Call .SetValue(TCOL.C_STATUS_C, "STATUS_C")
      Call .SetValue(TCOL.C_STATUS_D, "STATUS_D")
      Call .SetValue(TCOL.C_STATUS_E, "STATUS_E")
      Call .SetValue(TCOL.C_STATUS_F, "STATUS_F")
      Call .SetValue(TCOL.C_REMARK, "REMARK")

      For i = 1 To lngRowCount
         
         pData(TCOL.C_ORDER_NO) = i
         
         pData(TCOL.C_OFF_EQ_AUDIT_D_ID) = .GetValue(TCOL.C_OFF_EQ_AUDIT_D_ID)
         pData(TCOL.C_OFF_EQ_TYPE_ID) = .GetValue(TCOL.C_OFF_EQ_TYPE_ID)
         pData(TCOL.C_OFF_EQ_TYPE_CODE) = .GetValue(TCOL.C_OFF_EQ_TYPE_CODE)
         pData(TCOL.C_OFF_EQ_TYPE_NAME) = .GetValue(TCOL.C_OFF_EQ_TYPE_NAME)
         pData(TCOL.C_ASSET_OFF_EQ_ID) = .GetValue(TCOL.C_ASSET_OFF_EQ_ID)
         pData(TCOL.C_ASSET_OFF_EQ_CODE) = .GetValue(TCOL.C_ASSET_OFF_EQ_CODE)
         pData(TCOL.C_ASSET_OFF_EQ_NAME) = .GetValue(TCOL.C_ASSET_OFF_EQ_NAME)
         pData(TCOL.C_OFF_EQ_ID) = .GetValue(TCOL.C_OFF_EQ_ID)
         pData(TCOL.C_OFF_EQ_NO) = .GetValue(TCOL.C_OFF_EQ_NO)
         pData(TCOL.C_OFF_EQ_PROPERTY) = .GetValue(TCOL.C_OFF_EQ_PROPERTY)
         pData(TCOL.C_OFF_EQ_MODEL) = .GetValue(TCOL.C_OFF_EQ_MODEL)
         pData(TCOL.C_OFF_EQ_SERIAL_NO) = .GetValue(TCOL.C_OFF_EQ_SERIAL_NO)
         pData(TCOL.C_UNIT_ID) = .GetValue(TCOL.C_UNIT_ID)
         pData(TCOL.C_UNIT_CODE) = .GetValue(TCOL.C_UNIT_CODE)
         pData(TCOL.C_UNIT_SHORT_NAME) = .GetValue(TCOL.C_UNIT_SHORT_NAME)
         pData(TCOL.C_OFF_EQ_MAKE_ID) = .GetValue(TCOL.C_OFF_EQ_MAKE_ID)
         pData(TCOL.C_OFF_EQ_MAKE_CODE) = .GetValue(TCOL.C_OFF_EQ_MAKE_CODE)
         pData(TCOL.C_OFF_EQ_MAKE_NAME) = .GetValue(TCOL.C_OFF_EQ_MAKE_NAME)
         pData(TCOL.C_PRICE) = .GetValue(TCOL.C_PRICE)

         pData(TCOL.C_REMARK) = .GetValue(TCOL.C_REMARK)
         
         pData(TCOL.C_STATUS_A) = IIf(.GetValue(TCOL.C_STATUS_A) = "Y", "/", "")
         pData(TCOL.C_STATUS_B) = IIf(.GetValue(TCOL.C_STATUS_B) = "Y", "/", "")
         pData(TCOL.C_STATUS_C) = IIf(.GetValue(TCOL.C_STATUS_C) = "Y", "/", "")
         pData(TCOL.C_STATUS_D) = IIf(.GetValue(TCOL.C_STATUS_D) = "Y", "/", "")
         pData(TCOL.C_STATUS_E) = IIf(.GetValue(TCOL.C_STATUS_E) = "Y", "/", "")
         pData(TCOL.C_STATUS_F) = IIf(.GetValue(TCOL.C_STATUS_F) = "Y", "/", "")
   
         mCArray.Add pData
      Next i
   End With
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function FormatCommiteeName(ByVal pName As String) As String
On Error GoTo ErrHandle
   
   If Len(pName) > 0 Then
      FormatCommiteeName = "|(" & pName & ")|"
   Else
      FormatCommiteeName = "(||)"
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FormatCommiteeName")
   Err.Raise gErrhandler.LastErrNo, "FormatCommiteeName", gErrhandler.LastErrMsg
End Function

Private Function PrintCommitteeSignArea(mvsp As SVSP, ByVal pLevel As String, ByVal pName As String, ByVal pPosition As String)
   On Error GoTo ErrHandle
   Dim prntFormat As String
   Dim prntString As String
   Dim tmpY As Double
   
   Dim penStyle As PenStyleSettings

   With mvsp
   
      'sign
      Call .AddTable(SIGN_FORMAT_2, "", "|ชื่อ||" & pLevel & "|;", mCol())
      
      tmpY = .currentY
      .currentY = .currentY - CONST_ADJ_Y
      penStyle = .penStyle
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mvsp, mCol(), SIGN_FORMAT_2, 3, 3)
      .penStyle = penStyle
      .currentY = tmpY
      
      'name
      'reserve 3 columns for format committee's name
      Call .AddTable(SIGN_FORMAT_2, "", "|" & FormatCommiteeName(pName) & "|;", mCol())
      If Len(pName) = 0 Then
         tmpY = .currentY
         .currentY = .currentY - CONST_ADJ_Y
         penStyle = .penStyle
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mvsp, mCol(), SIGN_FORMAT_2, 3, 3)
         .penStyle = penStyle
         .currentY = tmpY
      End If

      'pos
      Call .AddTable(SIGN_FORMAT_2, "", "||" & pPosition & "||;", mCol())
'      If Len(pPosition) = 0 Then
'         tmpY = .currentY
'         .currentY = .currentY - CONST_ADJ_Y
'         Call DrawLineHorizonSpecial(mvsp, mCol(), SIGN_FORMAT_2, 3, 3)
'         .currentY = tmpY
'      End If
   
   End With

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCommitteeSignArea")
   Err.Raise gErrhandler.LastErrNo, "PrintCommitteeSignArea", gErrhandler.LastErrMsg
End Function

Private Sub PrintHeader()
   On Error GoTo ErrHandle
   Dim fb As Boolean
   Dim fz As Long
   Dim tb As Long
   Dim pw As Long
   Dim strprint As String
   Dim strFormat As String

   With mvsp

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbNone
      .FontSize = 14
      .FontBold = False
      
      .StartTable
      strFormat = "<20|^60|>20;"
      strprint = "||แบบ บชก.3;"
         
      Call .AddTable(strFormat, "", strprint, mCol())
         
      strprint = "|รายละเอียดผลการตรวจสอบครุภัณฑ์ประจำปี " & mBudgetYear & "|"
         
      Call .AddTable(strFormat, "", strprint, mCol())
         
      strprint = "|หน่วยงาน " & mOrgName & "|;"
         
      Call .AddTable(strFormat, "", strprint, mCol())
         
      strprint = "สังกัด " & mSubOrgName & "|;"
      Call .AddTable("<100|;", "", strprint, mCol())
         
'      Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 3, 1, 3)
'      Call .TableCell(G_FONTBOLDTOP, tcFontBold, 2, 2, 4, 2)

      .EndTable
      
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTable()
   On Error GoTo ErrHandle
   Dim fb As Boolean
   Dim fz As Long
   Dim tb As Long
   Dim pw As Long
   Dim strFormat As String
   Dim strprint As String

   With mvsp

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbAll
      .FontSize = 11
      .FontBold = False
   
      .StartTable
         
      strprint = "ราย" & vbCrLf & "การ" & vbCrLf & "ที่|ยี่ห้อ|ชื่อครุภัณฑ์|หมายเลขครุภัณฑ์|หมายเลขทะเบียน" & vbCrLf & "หมายเลขเครื่อง" & vbCrLf & "(ถ้ามี)|||||||;"
      Call .AddTable(HEAD_FORMAT_1, "", strprint, mCol())
         
      strprint = "|||||ดี|ชำรุด|เสื่อม" & vbCrLf & "คุณ" & vbCrLf & "ภาพ|สูญไป|เก็บไว้นาน" & vbCrLf & "ไม่นำ" & vbCrLf & "ไปใช้|หมด" & vbCrLf & "ความ" & vbCrLf & "จำเป็น|ความเห็นของ" & vbCrLf & "คณะกรรมการ;"
      Call .AddTable(HEAD_FORMAT_1, "", strprint, mCol())
         
      Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
      Call .TableCell(2, tcRowSpan, 1, 2, 2, 2)
      Call .TableCell(2, tcRowSpan, 1, 3, 2, 3)
      Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
      Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)
         
      Call .TableCell(7, tcColSpan, 1, 6, 1, 12)
      Call .TableCell("ผลการตรวจสอบ", tcText, 1, 6, 1, 6)
         
      Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 1, 12)
      Call .TableCell(taCenterTop, tcAlign, 2, 6, 2, 12)
         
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

Private Sub PrintRemarkV2(ByVal pStrFormat As String)
   On Error GoTo ErrHandle
   '   Dim strFormat As String
   '   Dim sArrRemark() As String
   '   Dim i As Long
   '
   '   If mRemark <> "" Then
   '      strFormat = "^7|<81|<12;"
   '
   '      With mVSP
   '            Call .AddTable(pStrFormat, "", "|||||||;", mCol())
   '
   '            Call CalText_MAdj(mVSP, strFormat, "|หมายเหุต " & mRemark & "|;", 2, "0|0.9|0", sArrRemark, True)
   '            For i = 0 To UBound(sArrRemark)
   '               .StartTable
   '                  Call .AddTable(pStrFormat, "", "|||||||;", mCol())
   '                  Call .TableCell(6, tcColSpan, 1, 2, 1, 7)
   '                  Call .TableCell(sArrRemark(i), tcText, 1, 2)
   '                  Call .TableCell(taLeftMiddle, tcColAlign, 1, 2)
   '               .EndTable
   '            Next i
   '      End With
   '   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintRemarkV2")
   Err.Raise gErrhandler.LastErrNo, "PrintRemarkV2", gErrhandler.LastErrMsg
End Sub

Private Function IsPrintSign(mvsp As SVSP) As Boolean
On Error GoTo ErrHandle

   With mvsp

      If (.currentY + .MarginBottom) > 3500 Then
         IsPrintSign = True
      End If
   
   End With

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsPrintSign")
   Err.Raise gErrhandler.LastErrNo, "IsPrintSign", gErrhandler.LastErrMsg
End Function

Private Sub PrintSign()
   On Error GoTo ErrHandle
   Dim fb As Boolean
   Dim fz As Long
   Dim tb As Long
   Dim pw As Long
   
   Dim strFormat As String
   Dim strprint As String

   Dim tY As Double
   
   Dim startSignY As Double
   Dim endSignY As Double
   Dim SignHeight As Double

   Dim penStyle As PenStyleSettings

   With mvsp

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder

      .TableBorder = tbNone
      .FontSize = 12
      .FontBold = False

      .FreeLine
            
      startSignY = .currentY

      strFormat = SIGN_FORMAT_1
      strprint = "|คณะกรรมการเริ่มทำการตรวจสอบวันที่|" & m_strAuditStartDate & "|เสร็จสิ้นวันที่|" & m_strAuditEndDate & "|;"
      
      Call .AddTable(strFormat, "", strprint, mCol())
      
      tY = .currentY
      .currentY = .currentY - CONST_ADJ_Y
      penStyle = .penStyle
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mvsp, mCol(), strFormat, 3, 3)
      Call DrawLineHorizonSpecial(mvsp, mCol(), strFormat, 5, 5)
      .penStyle = penStyle
      .currentY = tY
      
      .FreeLine
      .FreeLine
      
      Call PrintCommitteeSignArea(mvsp, "ประธานกรรมการ", m_strCommitteeName1, m_strCommitteePos1)
      .FreeLine
      Call PrintCommitteeSignArea(mvsp, "กรรมการ", m_strCommitteeName2, m_strCommitteePos2)
      .FreeLine
      Call PrintCommitteeSignArea(mvsp, "กรรมการ", m_strCommitteeName3, m_strCommitteePos3)
      
      endSignY = .currentY
      
      Debug.Print "SignArea Margin = " & endSignY - startSignY
      
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSignZone")
   Err.Raise gErrhandler.LastErrNo, "PrintSignZone", gErrhandler.LastErrMsg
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

Private Sub mvsp_EndPage()
   On Error GoTo ErrHandle
   Dim sPrint As String
   Dim sFormat As String

   With mvsp
      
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

Private Sub mvsp_NewPage()
   On Error GoTo ErrHandle

   If mvsp.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mvsp.SaveFile Then
         If Not mvsp.CancelPrintFile Then mvsp.CancelPrintFile = True
      End If
   End If
   
   If mvsp.CurrentPage = 1 Then
      Call PrintHeader
   End If

   Call PrintHeaderTable
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_newpage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_newpage", gErrhandler.LastErrMsg
End Sub

