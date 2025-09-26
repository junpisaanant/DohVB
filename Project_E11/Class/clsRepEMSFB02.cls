VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRepEMSFB02"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRptEMSFB02"
Private Const SCREEN_ID = "EMSSB03"
Private Const TITLE_NAME = "แบบรายงานขอซื้อ / จ้าง"

Private Const F101_HEADER_FORMAT  As String = "^5|^6|^7|^42|^20|^20" & VSP_NEW_LINE
Private Const F101_HEADER_FORMAT_L2  As String = "^5|^6|^7|^42|^10|^10|^10|^10" & VSP_NEW_LINE
Private Const F101_DETAIL_FORMAT  As String = "^5|>6|<7|<42|^10|>10|>10|>10" & VSP_NEW_LINE

Private Const F101_ACC_HEADER_FORMAT As String = "^14|^15|^22|^15|^35|^18" & VSP_NEW_LINE
Private Const F101_ACC_DETAIL_FORMAT As String = "<14|<15|^22|^15|<35|>18" & VSP_NEW_LINE

Private Const CHECKBOX_YES As String = "þ"
Private Const CHECKBOX_NO As String = "o"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1

Private f101_service As clsF101_DAO
Private f101_data As clsF101_DTO

Private mCArray As CgrdArray
Private mCArrayAcc As CgrdArray

Private mF101_ID As String
Private mCol() As Long

Private Const MARGIN_TOP_EX As Variant = 1440

Private mPrintDetailComplete As Boolean
Private mTextHeight1 As Double
Private mTextHeight2 As Double

Private mAccountTable() As String

Private Enum GRID_DATA
   COL_F101_ORDER_NO = 0
   COL_QUANTITY
   COL_UNIT_NAME
   COL_ORDER_DETAIL
   COL_LAST_PRICE_DATE
   COL_LAST_PRICE
   COL_QUOTATION_PRICE
   COL_TOTAL_QUOTATION_PRICE
   COL_REMARK_S
   COL_COUNT
End Enum

Private Enum GRID_DATA_ACC
   COL_PLAN_CODE = 0
   COL_PROJECT_CODE
   COL_FUND_CODE
   COL_MONEY_CODE
   COL_ACC_NAME
   COL_RESERVE_AMT
   COL_COUNT
End Enum

Public Property Let SET_F101_ID(ByVal value As String)
   mF101_ID = value
End Property

Public Property Let SET_VSP(ByVal value As SVSP)
   Set mVSP = value
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set f101_service = New clsF101_DAO
   Set f101_data = New clsF101_DTO

   Set mCArray = New CgrdArray
   Set mCArrayAcc = New CgrdArray

   Call mCArray.init(GRID_DATA.COL_COUNT)
   Call mCArray.init(GRID_DATA_ACC.COL_COUNT)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Set f101_service = Nothing
   Set f101_data = Nothing

   Set mCArray = Nothing
   Set mCArrayAcc = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   Dim blnFontBold As Boolean
   Dim intFontSize As Integer
   Dim tbsTableBorder As TableBorderSettings

   With mVSP

      blnFontBold = .FontBold
      intFontSize = .FontSize
      tbsTableBorder = .TableBorder

      If .CurrentPage = 1 Then
         Call PrintReportHeader
      End If

      If Not mPrintDetailComplete Then
         Call PrintTableHeader
      End If

      .FontBold = blnFontBold
      .FontSize = intFontSize
      .TableBorder = tbsTableBorder

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Public Function Preview() As Boolean
On Error GoTo ErrHandle

   Preview = False
   
   f101_data.SET_F101_ID = mF101_ID
   
   If Not Operate Then GoTo BEFORE_EXIT

   Preview = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview")
   Err.Raise gErrhandler.LastErrNo, "Preview", gErrhandler.LastErrMsg
End Function

Private Function RepEMSFB02() As Boolean
On Error GoTo ErrHandle
   
   RepEMSFB02 = False
   
   Call mCArray.Clear
   Call mCArrayAcc.Clear
   
   If Not f101_service.RepEMSFB02(f101_data) Then GoTo BEFORE_EXIT
   
   Set mCArray = f101_data.GET_CARRAY
   Set mCArrayAcc = f101_data.GET_CARRAY_ACC
   
   RepEMSFB02 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB02")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB02", gErrhandler.LastErrMsg
End Function

Private Function Operate() As Boolean
On Error GoTo ErrHandle

   Dim strformat As String
   Dim strprint As String
   Dim i As Integer
   Dim dblTmpY As Double
   Dim intFontSize As Integer

   Dim dblAccountTableHeight As Double
   Dim dblDetailHeight As Double
   Dim dblTempTopYDetail As Double
   Dim dblTempButtomYDetail As Double

   Dim lngMaxUBound As Long
   Dim isReserved As Boolean
   
   Operate = False
   
   If Not RepEMSFB02() Then GoTo BEFORE_EXIT
   
   If f101_data.GET_RESERVE_STATUS = RESERVE_STATUS_CLOSE Then
      isReserved = True
   End If
   
   If isReserved And mCArrayAcc.ItemCount > 0 Then
      ReDim mAccountTable(mCArrayAcc.ItemCount) As String
      For i = 1 To mCArrayAcc.ItemCount
         mAccountTable(i - 1) = mCArrayAcc(i, GRID_DATA_ACC.COL_PLAN_CODE) & "|" & _
                                mCArrayAcc(i, GRID_DATA_ACC.COL_PROJECT_CODE) & "|" & _
                                mCArrayAcc(i, GRID_DATA_ACC.COL_FUND_CODE) & "|" & _
                                mCArrayAcc(i, GRID_DATA_ACC.COL_MONEY_CODE) & "|" & _
                                mCArrayAcc(i, GRID_DATA_ACC.COL_ACC_NAME) & "|" & _
                                Format_Number(mCArrayAcc(i, GRID_DATA_ACC.COL_RESERVE_AMT)) & _
                                VSP_NEW_LINE
      Next
   End If
   
   With mVSP
      
      .TableSep = VSP_TABLE_SEP
      .newlineSymbol = VSP_NEW_LINE
      .MarginTop = G_MARGINTOP
      .MarginBottom = 360
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = orPortrait

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL

      .StartDoc (True)

      ' ผู้ขออนุมัติ
      'Calculate Table
      mTextHeight1 = 0
      strformat = ">15|^30|<25|^20|^10" & VSP_NEW_LINE
      strprint = "||||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight1)
      strprint = "(ลงนาม)|||" & ThaiShortDate(f101_data.GET_PROPOSE_DATE) & "|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight1)
      strprint = "(|" & f101_data.GET_PROPOSE_NAME & "|)|วันที่|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight1)
      strprint = "ตำแหน่ง|" & f101_data.GET_PROPOSE_POS & "|||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight1)
      'End Calculate Table

      ' รหัสบัญชี
      'Calculate Table
      mTextHeight2 = 0
      strformat = "^100|" & VSP_NEW_LINE
      strprint = "รหัสบัญชี|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)

      dblTempTopYDetail = mTextHeight2
      
      If isReserved And mCArrayAcc.ItemCount > 0 Then
         If UBound(mAccountTable) >= 0 Then
            strformat = F101_ACC_HEADER_FORMAT
            
            For i = 0 To UBound(mAccountTable) - 1
               strprint = mAccountTable(i)
               Call CalTable(mVSP, mCol, strformat, strprint, dblAccountTableHeight)
            Next
         End If
      End If

      strformat = F101_ACC_HEADER_FORMAT
      strprint = "แผนงาน|งาน/โครงการ|ศูนย์ต้นทุน|แหล่งของเงิน|กิจกรรมหลัก|งบประมาณ" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strprint = "|||||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strprint = "|||||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strprint = "|||||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strprint = "|||||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strprint = "|||||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)

      dblTempButtomYDetail = mTextHeight2
      dblDetailHeight = dblTempButtomYDetail - dblTempTopYDetail

      'ถ้าข้อมูลรายการรหัสบัญชีมีมากกว่า 5 บรรทัด + ส่วนที่เกินไปใน ผลรวมความสูงที่คำนวณได้
      If dblAccountTableHeight > dblDetailHeight Then
         mTextHeight2 = mTextHeight2 + (dblAccountTableHeight - dblDetailHeight)
      End If

      strformat = "^18|^3|<20|^3|<20|^36" & VSP_NEW_LINE
      strprint = "||มีงบประมาณ||รอเงินงบประมาณ|ตรวจสอบแล้ว  เห็นควรดำเนินการต่อไป" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strformat = ">10|^30|<5|>15|^30|<10" & VSP_NEW_LINE
      strprint = "(ลงนาม)|||(ลงนาม)||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strprint = "(|" & f101_data.GET_CONTROL_BUDGET_NAME & "|)|(|" & f101_data.GET_AUDIT_NAME & "|)" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strprint = "ตำแหน่ง|" & f101_data.GET_CONTROL_BUDGET_POS & "||ตำแหน่ง|" & f101_data.GET_AUDIT_NAME & "|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strprint = "|ผู้ควบคุมงบประมาณ||วันที่|" & ThaiShortDate(f101_data.GET_AUDIT_DATE) & "|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strprint = "วันที่|" & ThaiShortDate(f101_data.GET_CONTROL_BUDGET_DATE) & "||||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strformat = ">35|^30|<35" & VSP_NEW_LINE
      strprint = "|||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strprint = "|อนุมัติให้ดำเนินการได้|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strprint = "(ลงนาม)||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strprint = "(|" & f101_data.GET_APPROVE_NAME & "|)" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strprint = "ตำแหน่ง|" & f101_data.GET_APPROVE_POS & "|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      strprint = "วันที่|" & ThaiShortDate(f101_data.GET_APPROVE_DATE) & "|" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      intFontSize = .FontSize
      .FontSize = 10
      strformat = "^3|<97" & VSP_NEW_LINE
      strprint = "|หมายเหตุ  กรณีจ้างใดที่ไม่สามารถใช้แบบฟอร์มนี้ได้  ขอให้ดำเนินการให้เป็นไปตามระเบียบสำนักนายกรัฐมนตรีว่าด้วยการพัสดุ  พ.ศ. 2535  และที่แก้ไขเพิ่มเติม" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, mTextHeight2)
      .FontSize = intFontSize
      'End Calculate Table

      Call PrintTableDetail

      mPrintDetailComplete = True

      ' ผู้ขออนุมัติ
      If Not CheckNotExceedPage(mVSP, mTextHeight1) Then
         .NewPage
      End If

      strformat = ">15|^30|<25|^20|^10" & VSP_NEW_LINE
      strprint = "||||" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)

      strprint = "(ลงนาม)|||" & ThaiShortDate(f101_data.GET_PROPOSE_DATE) & "|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotUnderLine(mVSP, strformat, 2, 75)
      Call DrawDotUnderLine(mVSP, strformat, 4, 75)

      strprint = "(|" & f101_data.GET_PROPOSE_NAME & "|)|วันที่|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotUnderLine(mVSP, strformat, 2, 75)

      strprint = "ตำแหน่ง|" & f101_data.GET_PROPOSE_POS & "|||" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotUnderLine(mVSP, strformat, 2, 75)

      ' รหัสบัญชี ------------------------------------------------------------------------
      If Not CheckNotExceedPage(mVSP, mTextHeight2) Then
         .NewPage
         .currentY = MARGIN_TOP_EX
      End If

      .TableBorder = tbAll
      strformat = "^100|" & VSP_NEW_LINE
      strprint = "รหัสบัญชี|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      strformat = F101_ACC_HEADER_FORMAT
      strprint = "แผนงาน|งาน/โครงการ|ศูนย์ต้นทุน|แหล่งของเงิน|กิจกรรมหลัก|งบประมาณ" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      
      If isReserved And mCArrayAcc.ItemCount > 0 Then
         dblTmpY = .currentY
         .TableBorder = tbColumns
         strformat = F101_ACC_DETAIL_FORMAT
         
         For i = 0 To UBound(mAccountTable) - 1
            strprint = mAccountTable(i)
            Call .AddTable_MAdj(strformat, strprint, mCol, "0.9|0.9|||0.95|")
         Next
         
         Dim retData() As String
         lngMaxUBound = 0
         For i = 0 To UBound(Split(strformat, "|"))
            Call CalText_MAdj(mVSP, strformat, strprint, (i + 1), "0.9|0.9|||0.95|", retData, True)
            If UBound(retData) > lngMaxUBound Then
               lngMaxUBound = UBound(retData)
            End If
         Next i

         If ((lngMaxUBound + 1) < 5) Then
            For i = 1 To (5 - (lngMaxUBound + 1))
               strprint = "|||||" & VSP_NEW_LINE
               Call .AddTable(strformat, "", strprint, mCol)
            Next i
         End If
      Else
         dblTmpY = .currentY
         .TableBorder = tbColumns
         strprint = "|||||" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
         strprint = "|||||" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
         strprint = "|||||" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
         strprint = "|||||" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
         strprint = "|||||" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
      End If

      .TableBorder = tbTop
      strformat = "^18|^3|<20|^3|<20|^36" & VSP_NEW_LINE
      strprint = "|" & IIf(isReserved, CHECKBOX_YES, CHECKBOX_NO) & "|มีงบประมาณ|" & IIf(isReserved, CHECKBOX_NO, CHECKBOX_YES) & "|รอเงินงบประมาณ|ตรวจสอบแล้ว  เห็นควรดำเนินการต่อไป" & VSP_NEW_LINE
      
      .StartTable
         Call .AddTable(strformat, "", strprint, mCol)
         Call .TableCell("Wingdings", tcFontName, 1, 2)
         Call .TableCell("Wingdings", tcFontName, 1, 4)
      .EndTable

      'สิ้นสุดตารางรหัสบัญชี -------------------------------------------------------------------

      .TableBorder = tbNone
      strformat = ">10|^30|<5|>15|^30|<10" & VSP_NEW_LINE
      strprint = "(ลงนาม)|||(ลงนาม)||" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotUnderLine(mVSP, strformat, 2, 75)
      Call DrawDotUnderLine(mVSP, strformat, 5, 75)

      strprint = "(|" & f101_data.GET_CONTROL_BUDGET_NAME & "|)|(|" & f101_data.GET_APPROVE_NAME & "|)" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotUnderLine(mVSP, strformat, 2, 75)
      Call DrawDotUnderLine(mVSP, strformat, 5, 75)

      strprint = "ตำแหน่ง|" & f101_data.GET_CONTROL_BUDGET_POS & "||ตำแหน่ง|" & f101_data.GET_APPROVE_POS & "|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotUnderLine(mVSP, strformat, 2, 75)
      Call DrawDotUnderLine(mVSP, strformat, 5, 75)

      strprint = "|ผู้ควบคุมงบประมาณ||วันที่|" & ThaiShortDate(f101_data.GET_APPROVE_DATE) & "|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotUnderLine(mVSP, strformat, 5, 75)

      strprint = "วันที่|" & ThaiShortDate(f101_data.GET_CONTROL_BUDGET_DATE) & "||||" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotUnderLine(mVSP, strformat, 2, 75)

      .TableBorder = tbTop
      strformat = ">35|^30|<35" & VSP_NEW_LINE
      strprint = "|||" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)

      .TableBorder = tbNone
      strprint = "|อนุมัติให้ดำเนินการได้|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)

      strprint = "(ลงนาม)||" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotUnderLine(mVSP, strformat, 2, 75)

      strprint = "(|" & f101_data.GET_APPROVE_NAME & "|)" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotUnderLine(mVSP, strformat, 2, 75)

      strprint = "ตำแหน่ง|" & f101_data.GET_APPROVE_POS & "|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotUnderLine(mVSP, strformat, 2, 75)

      strprint = "วันที่|" & ThaiShortDate(f101_data.GET_APPROVE_DATE) & "|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawDotUnderLine(mVSP, strformat, 2, 75)

      Call .DrawLine(.MarginLeft, dblTmpY, .MarginLeft, .currentY)
      Call .DrawLine(.PageWidth - .MarginRight, dblTmpY, .PageWidth - .MarginRight, .currentY)

      .TableBorder = tbTop
      intFontSize = .FontSize
      .FontSize = 10
      strformat = "^2|<98" & VSP_NEW_LINE
      strprint = "|หมายเหตุ  กรณีจ้างใดที่ไม่สามารถใช้แบบฟอร์มนี้ได้  ขอให้ดำเนินการให้เป็นไปตามระเบียบสำนักนายกรัฐมนตรีว่าด้วยการพัสดุ  พ.ศ. 2535  และที่แก้ไขเพิ่มเติม" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      .FontSize = intFontSize
      .TableBorder = tbNone

      .EndDoc

   End With

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function


Private Sub PrintReportHeader()
On Error GoTo ErrHandle
   
   Dim blnPartTypeS As Boolean
   Dim strprint As String
   Dim strformat As String
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then blnPartTypeS = True
   
   With mVSP

      strformat = "^30|^40|>30" & VSP_NEW_LINE
      strprint = "|กรมทางหลวง|พ.1-01"
      .StartTable
      Call .AddTable(strformat, "", strprint, mCol)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      .EndTable

      strprint = "|" & TITLE_NAME & "|กรมทางหลวง" & VSP_NEW_LINE
      .StartTable
      Call .AddTable(strformat, "", strprint, mCol)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 2)
      .EndTable
      '-----------------------------------------------------
      If gCurrAppPartType = PART_TYPE_S Then
         Call DrawLineStrikethrough(5425, 5675, 0, 0, 180)
      Else
         Call DrawLineStrikethrough(5830, 6180, 0, 0, 180)
      End If
      '-----------------------------------------------------
      
      
      strprint = "||เริ่มใช้ 19 ธ.ค. 45" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)

      strformat = "<8|<92" & VSP_NEW_LINE
      strprint = "เลขที่|" & f101_data.GET_F101_NO & "" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      
      
      '-----------------------------------------------------
      If gCurrAppPartType = PART_TYPE_S Then
         Call DrawLineStrikethrough(1470, 1660, 0, 0, -160)
      Else
         Call DrawLineStrikethrough(1720, 1970, 0, 0, -160)
      End If
      '-----------------------------------------------------
      strformat = "<8|<12|<80" & VSP_NEW_LINE
      strprint = "เรื่อง|ขออนุมัติซื้อ/จ้าง|" & f101_data.GET_SUBJECT & "" & VSP_NEW_LINE
      Call .AddTable_MAdj(strformat, strprint, mCol, "||0.9")
      
      strformat = "<8|<92" & VSP_NEW_LINE
      strprint = "เรียน|" & f101_data.GET_INFORM & "" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      
      
      '-----------------------------------------------------
      If gCurrAppPartType = PART_TYPE_S Then
         Call DrawLineStrikethrough(2440, 2630, 0, 0, -160)
      Else
         Call DrawLineStrikethrough(2680, 2920, 0, 0, -160)
      End If
      '-----------------------------------------------------
      strformat = "<100|" & VSP_NEW_LINE
      strprint = Space$(24) & "เหตุผลที่ขออนุมัติซื้อ/จ้าง  " & f101_data.GET_REASON & "|" & VSP_NEW_LINE
      Call .AddTable_MAdj(strformat, strprint, mCol, "0.95|" & VSP_NEW_LINE)

      strformat = IIf(blnPartTypeS, "^12|<25|^3|<15|^3|<37|^5", "^12|<25|^3|<37|^3|<15|^5") & VSP_NEW_LINE
      strprint = "|ฉะนั้น จึงเรียนมาเพื่อขอนุมัติ|" & IIf(blnPartTypeS, CHECKBOX_NO, CHECKBOX_YES) & _
                 "|จัดซื้อโดยวิธี " & IIf(blnPartTypeS, " ...........", f101_data.GET_PROCURE_METHOD_DESC) & _
                 "|" & IIf(blnPartTypeS, CHECKBOX_YES, CHECKBOX_NO) & _
                 "|จัดจ้างโดยวิธี " & IIf(blnPartTypeS, f101_data.GET_PROCURE_METHOD_DESC, " ...........") & _
                 "|" & VSP_NEW_LINE
      
      .StartTable
         Call .AddTable(strformat, "", strprint, mCol)
         Call .TableCell("Wingdings", tcFontName, 1, 3)
         Call .TableCell("Wingdings", tcFontName, 1, 5)
      .EndTable
      '-----------------------------------------------------
      If gCurrAppPartType = PART_TYPE_S Then
         Call DrawLineStrikethrough(6950, 7140, 0, 0, -160)
      Else
         Call DrawLineStrikethrough(7210, 7450, 0, 0, -160)
      End If
      '-----------------------------------------------------
      strformat = "<8|<52|<40" & VSP_NEW_LINE
      strprint = "เนื่องจาก|" & f101_data.GET_PROCURE_REASON & "|วงเงินที่จะซื้อ/จ้าง  " & Format_Number(f101_data.GET_EXPECT_PRICE) & "  บาท" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)

      strformat = "<100|" & VSP_NEW_LINE
      strprint = "ต้องการใช้พัสดุหรือให้งานนั้นแล้วเสร็จภายใน  "
      '-----------------------------------------------------
      If f101_data.GET_EXPECT_DATE_TYPE = "D" Then
         strprint = strprint & ThaiShortDate(f101_data.GET_EXPECT_DATE_FR) & " - " & ThaiShortDate(f101_data.GET_EXPECT_DATE_TO)
      Else
         strprint = strprint & f101_data.GET_EXPECT_DATE & "  " & f101_data.GET_EXPECT_DATE_TYPE
      End If
      '-----------------------------------------------------
      strprint = strprint & "  และขอแต่งตั้งคณะกรรมการ ดังนี้|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)

      If Len(f101_data.GET_EXAMINE1_NAME) <> 0 Then
         strformat = "<40|<37|<23" & VSP_NEW_LINE
         strprint = f101_data.GET_EXAMINE1_NAME & "|ตำแหน่ง  " & f101_data.GET_EXAMINE1_POS & "|" & f101_data.GetExamineResDesc(f101_data.GET_EXAMINE1_RES)
         Call .AddTable(strformat, "", strprint, mCol)
      End If

      If Len(f101_data.GET_EXAMINE2_NAME) <> 0 Then
         strformat = "<40|<37|<23" & VSP_NEW_LINE
         strprint = f101_data.GET_EXAMINE2_NAME & "|ตำแหน่ง  " & f101_data.GET_EXAMINE2_POS & "|" & f101_data.GetExamineResDesc(f101_data.GET_EXAMINE2_RES)
         Call .AddTable(strformat, "", strprint, mCol)
      End If

      If Len(f101_data.GET_EXAMINE3_NAME) <> 0 Then
         strformat = "<40|<37|<23" & VSP_NEW_LINE
         strprint = f101_data.GET_EXAMINE3_NAME & "|ตำแหน่ง  " & f101_data.GET_EXAMINE2_POS & "|" & f101_data.GetExamineResDesc(f101_data.GET_EXAMINE3_RES)
         Call .AddTable(strformat, "", strprint, mCol)
      End If
      
      If Len(f101_data.GET_EXAMINE4_NAME) <> 0 Then
         strformat = "<40|<37|<23" & VSP_NEW_LINE
         strprint = f101_data.GET_EXAMINE4_NAME & "|ตำแหน่ง  " & f101_data.GET_EXAMINE4_POS & "|" & f101_data.GetExamineResDesc(f101_data.GET_EXAMINE4_RES)
         Call .AddTable(strformat, "", strprint, mCol)
      End If
      
      If Len(f101_data.GET_EXAMINE5_NAME) <> 0 Then
         strformat = "<40|<37|<23" & VSP_NEW_LINE
         strprint = f101_data.GET_EXAMINE5_NAME & "|ตำแหน่ง  " & f101_data.GET_EXAMINE5_POS & "|" & f101_data.GetExamineResDesc(f101_data.GET_EXAMINE5_RES)
         Call .AddTable(strformat, "", strprint, mCol)
      End If
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReportHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintReportHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTableHeader()
On Error GoTo ErrHandle

   Dim strprint As String
   Dim strformat As String
   Dim dblStartY As Double
   Dim tbsTableBorder As TableBorderSettings

   With mVSP

      tbsTableBorder = .TableBorder
      .TableBorder = tbNone

      If .CurrentPage <> 1 Then
         strformat = "<8|<92" & VSP_NEW_LINE
         strprint = "เลขที่|" & f101_data.GET_F101_NO & "" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
      End If

      .TableBorder = tbAll
      dblStartY = .currentY

      strformat = F101_HEADER_FORMAT
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 6)
      .TableBorder = tbColumns
      strprint = "ลำดับ|จำนวน|หน่วย|รายการ|ราคาครั้งหลังสุด|ราคาที่สืบทราบ/ประมาณได้" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 5, 6)

      strformat = F101_HEADER_FORMAT_L2
      strprint = "ที่||||ว.ด.ป.|หน่วยละ|หน่วยละ|รวม" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 8)

      Call .DrawLine(.MarginLeft, dblStartY, .MarginLeft, .currentY)
      Call .DrawLine(.PageWidth - .MarginRight, dblStartY, .PageWidth - .MarginRight, .currentY)

      .TableBorder = tbsTableBorder

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTableHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintTableHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTableDetail()
On Error GoTo ErrHandle

   Dim strformat As String
   Dim strprint As String
   Dim i As Integer
   Dim dblStartY As Double
   Dim dblTextHeightSummary As Double
   Dim dblTextHeightTotalUnit As Double
   Dim dblTextHeightRow As Double
   Dim blnPrintVoid As Boolean

   With mVSP

      .TableBorder = tbAll

      ' Calculate Table
      dblTextHeightSummary = 0

      strformat = F101_DETAIL_FORMAT
      strprint = "|||||||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
      
      strformat = "^5|>6|<7|>42|^10|>10|>10|>10" & VSP_NEW_LINE
      Select Case f101_data.GET_VAT_TYPE
         Case gVatType.IncVat
            strprint = "|||ราคารวมภาษีมูลค่าเพิ่ม||||" & Format_Number(f101_data.GET_TOT_AMOUNT) & "" & VSP_NEW_LINE
            Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
            strprint = "|||ราคาสินค้า||||" & Format_Number(f101_data.GET_TOT_AMT_NOVAT) & "" & VSP_NEW_LINE
            Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
            strprint = "|||ภาษีมูลค่าเพิ่ม  " & f101_data.GET_VAT_RATE & " %||||" & Format_Number(f101_data.GET_VAT_AMT) & "" & VSP_NEW_LINE
            Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)

         Case gVatType.ExcVat
            strprint = "|||ราคาสินค้า||||" & Format_Number(f101_data.GET_TOT_AMT_NOVAT) & "" & VSP_NEW_LINE
            Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
            strprint = "|||ภาษีมูลค่าเพิ่ม  " & f101_data.GET_VAT_RATE & " %||||" & Format_Number(f101_data.GET_VAT_AMT) & "" & VSP_NEW_LINE
            Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
            strprint = "|||รวมเป็นเงิน||||" & Format_Number(f101_data.GET_TOT_AMOUNT) & "" & VSP_NEW_LINE
            Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)

         Case gVatType.NoVat
            strprint = "|||รวมเป็นเงิน||||" & Format_Number(f101_data.GET_TOT_AMOUNT) & "" & VSP_NEW_LINE
            Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
      End Select

      blnPrintVoid = True

      If Len(f101_data.GET_ASSESS1_NAME) <> 0 Then
         blnPrintVoid = False

         strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
         strprint = "|คณะกรรมการประเมินราคากลาง|||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
         
         strprint = "|" & f101_data.GET_ASSESS1_NAME & "     " & f101_data.GET_ASSESS1_POS & "||ประธานกรรมการ|" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)

         strprint = "|" & f101_data.GET_ASSESS2_NAME & "     " & f101_data.GET_ASSESS2_POS & "||กรรมการ|" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)

         strprint = "|" & f101_data.GET_ASSESS3_NAME & "     " & f101_data.GET_ASSESS3_POS & "||กรรมการ|" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
      End If
      
      Select Case f101_data.GET_PROCURE_METHOD
         Case gProcureMethod.Quotation
            If Len(f101_data.GET_RECEIVE_CASE1_NAME) <> 0 Or _
               Len(f101_data.GET_RECEIVE_CASE2_NAME) <> 0 Then
               blnPrintVoid = False
               
               strformat = F101_DETAIL_FORMAT
               strprint = "|||||||" & VSP_NEW_LINE
               Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
               
               strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
               strprint = "|เจ้าหน้าที่รับซองฯ เปิดราคา|||" & VSP_NEW_LINE
               Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
               
               If Len(f101_data.GET_RECEIVE_CASE1_NAME) <> 0 Then
                  strprint = "|" & f101_data.GET_RECEIVE_CASE1_NAME & "     " & f101_data.GET_RECEIVE_CASE1_POS & "||ผู้รับซองเปิดราคา คนที่ 1|" & VSP_NEW_LINE
                  Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
               End If
               
               If Len(f101_data.GET_RECEIVE_CASE2_NAME) <> 0 Then
                  strprint = "|" & f101_data.GET_RECEIVE_CASE2_NAME & "     " & f101_data.GET_RECEIVE_CASE2_POS & "||ผู้รับซองเปิดราคา คนที่ 2|" & VSP_NEW_LINE
                  Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
               End If
            End If
            
            If Len(f101_data.GET_COMMITTEE1_NAME) <> 0 Or _
               Len(f101_data.GET_COMMITTEE2_NAME) <> 0 Or _
               Len(f101_data.GET_COMMITTEE3_NAME) <> 0 Then
               blnPrintVoid = False
               
               strformat = F101_DETAIL_FORMAT
               strprint = "|||||||" & VSP_NEW_LINE
               Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
               
               strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
               strprint = "|คณะกรรมการเปิดซองสอบราคา|||" & VSP_NEW_LINE
               Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
               
               If Len(f101_data.GET_COMMITTEE1_NAME) <> 0 Then
                  strprint = "|" & f101_data.GET_COMMITTEE1_NAME & "     " & f101_data.GET_COMMITTEE1_POS & "||ประธานกรรมการ|" & VSP_NEW_LINE
                  Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
               End If
               
               If Len(f101_data.GET_COMMITTEE2_NAME) <> 0 Then
                  strprint = "|" & f101_data.GET_COMMITTEE2_NAME & "     " & f101_data.GET_COMMITTEE2_POS & "||กรรมการ|" & VSP_NEW_LINE
                  Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
               End If
               
               If Len(f101_data.GET_COMMITTEE3_NAME) <> 0 Then
                  strprint = "|" & f101_data.GET_COMMITTEE3_NAME & "     " & f101_data.GET_COMMITTEE3_POS & "||กรรมการ|" & VSP_NEW_LINE
                  Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
               End If
            End If

         Case gProcureMethod.Tender
            blnPrintVoid = False
            
            strformat = F101_DETAIL_FORMAT
            strprint = "|||||||" & VSP_NEW_LINE
            Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
            
            strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
            strprint = "|คณะกรรมการประกวดราคา|||" & VSP_NEW_LINE
            Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
            
            strprint = "|" & f101_data.GET_TENDER1_NAME & "     " & f101_data.GET_TENDER1_POS & "||" & f101_data.GetTenderResDesc(f101_data.GET_TENDER1_RES) & "|" & VSP_NEW_LINE
            Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
            
            strprint = "|" & f101_data.GET_TENDER2_NAME & "     " & f101_data.GET_TENDER2_POS & "||" & f101_data.GetTenderResDesc(f101_data.GET_TENDER2_RES) & "|" & VSP_NEW_LINE
            Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
            
            strprint = "|" & f101_data.GET_TENDER3_NAME & "     " & f101_data.GET_TENDER3_POS & "||" & f101_data.GetTenderResDesc(f101_data.GET_TENDER3_RES) & "|" & VSP_NEW_LINE
            Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
            
            If Len(f101_data.GET_TENDER4_NAME) <> 0 Then
               strprint = "|" & f101_data.GET_TENDER4_NAME & "     " & f101_data.GET_TENDER4_POS & "||" & f101_data.GetTenderResDesc(f101_data.GET_TENDER4_RES) & "|" & VSP_NEW_LINE
               Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
            End If
            
            If Len(f101_data.GET_TENDER5_NAME) <> 0 Then
               strprint = "|" & f101_data.GET_TENDER5_NAME & "     " & f101_data.GET_TENDER5_POS & "||" & f101_data.GetTenderResDesc(f101_data.GET_TENDER5_RES) & "|" & VSP_NEW_LINE
               Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
            End If
            
            If Len(f101_data.GET_TENDER6_NAME) <> 0 Then
               strprint = "|" & f101_data.GET_TENDER6_NAME & "     " & f101_data.GET_TENDER6_POS & "||" & f101_data.GetTenderResDesc(f101_data.GET_TENDER6_RES) & "|" & VSP_NEW_LINE
               Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
            End If
            
            If Len(f101_data.GET_TENDER7_NAME) <> 0 Then
               strprint = "|" & f101_data.GET_TENDER7_NAME & "     " & f101_data.GET_TENDER7_POS & "||" & f101_data.GetTenderResDesc(f101_data.GET_TENDER7_RES) & "|" & VSP_NEW_LINE
               Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
            End If
      End Select
      
      If Len(f101_data.GET_REMARK1) <> 0 Then
         blnPrintVoid = False

         strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
         strprint = "|" & f101_data.GET_REMARK1 & "|||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
      End If

      If Len(f101_data.GET_REMARK2) <> 0 Then
         blnPrintVoid = False

         strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
         strprint = "|" & f101_data.GET_REMARK2 & "|||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
      End If

      If Len(f101_data.GET_REMARK3) <> 0 Then
         blnPrintVoid = False

         strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
         strprint = "|" & f101_data.GET_REMARK3 & "|||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
      End If

      If Len(f101_data.GET_REMARK4) <> 0 Then
         blnPrintVoid = False

         strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
         strprint = "|" & f101_data.GET_REMARK4 & "|||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
      End If

      If Len(f101_data.GET_REMARK5) <> 0 Then
         blnPrintVoid = False

         strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
         strprint = "|" & f101_data.GET_REMARK5 & "|||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
      End If
      
      If blnPrintVoid Then
         strformat = F101_DETAIL_FORMAT
         strprint = "|||||||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightSummary)
      End If

      dblTextHeightTotalUnit = 0
      strformat = "^20|<80" & VSP_NEW_LINE
      strprint = "|รวมทั้งสิ้น  " & Format_Number(f101_data.GET_ROW_COUNT, 0, , True) & "  รายการ  จำนวน  " & Format_Number(f101_data.GET_TOT_LIST, 0, , True) & "  หน่วย" & Space$(10) & "เป็นเงิน  " & Format_Number(f101_data.GET_TOT_AMOUNT) & "  บาท"
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightTotalUnit)
      ' End Calculate Table

      strformat = F101_DETAIL_FORMAT
      For i = 1 To mCArray.ItemCount
         dblTextHeightRow = 0
         strprint = mCArray(i, GRID_DATA.COL_F101_ORDER_NO) & "|" _
                  & Format_Number(mCArray(i, GRID_DATA.COL_QUANTITY), 0, , True) & "|" _
                  & mCArray(i, GRID_DATA.COL_UNIT_NAME) & "|" _
                  & mCArray(i, GRID_DATA.COL_ORDER_DETAIL) & vbCrLf & mCArray(i, GRID_DATA.COL_REMARK_S) & "|" _
                  & ThaiDate(mCArray(i, GRID_DATA.COL_LAST_PRICE_DATE)) & "|" _
                  & Format_Number(mCArray(i, GRID_DATA.COL_LAST_PRICE), , , True) & "|" _
                  & Format_Number(mCArray(i, GRID_DATA.COL_QUOTATION_PRICE), , , True) & "|" _
                  & Format_Number(mCArray(i, GRID_DATA.COL_TOTAL_QUOTATION_PRICE), , , True) & "" & VSP_NEW_LINE

         Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightRow)
         If i + 1 > mCArray.ItemCount Then
            If Not CheckNotExceedPage(mVSP, dblTextHeightRow + dblTextHeightSummary + dblTextHeightTotalUnit + mTextHeight1) Then
               .NewPage
            End If
         End If

         Call .AddTable_MAdj(strformat, strprint, mCol, "0|0|0|0.9|0|0|0|0")
      Next

      strprint = "|||||||" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      
      strformat = "^5|>6|<7|<42|^10|>10|>10|>10" & VSP_NEW_LINE
      Select Case f101_data.GET_VAT_TYPE
         Case gVatType.IncVat
            strprint = "|||ราคารวมภาษีมูลค่าเพิ่ม||||" & Format_Number(f101_data.GET_TOT_AMOUNT) & "" & VSP_NEW_LINE
            Call .AddTable(strformat, "", strprint, mCol)
            strprint = "|||ราคาสินค้า||||" & Format_Number(f101_data.GET_TOT_AMT_NOVAT) & "" & VSP_NEW_LINE
            Call .AddTable(strformat, "", strprint, mCol)
            strprint = "|||ภาษีมูลค่าเพิ่ม  " & f101_data.GET_VAT_RATE & " %||||" & Format_Number(f101_data.GET_VAT_AMT) & "" & VSP_NEW_LINE
            Call .AddTable(strformat, "", strprint, mCol)

         Case gVatType.ExcVat
            strprint = "|||ราคาสินค้า||||" & Format_Number(f101_data.GET_TOT_AMT_NOVAT) & "" & VSP_NEW_LINE
            Call .AddTable(strformat, "", strprint, mCol)
            strprint = "|||ภาษีมูลค่าเพิ่ม  " & f101_data.GET_VAT_RATE & " %||||" & Format_Number(f101_data.GET_VAT_AMT) & "" & VSP_NEW_LINE
            Call .AddTable(strformat, "", strprint, mCol)
            strprint = "|||รวมเป็นเงิน||||" & Format_Number(f101_data.GET_TOT_AMOUNT) & "" & VSP_NEW_LINE
            Call .AddTable(strformat, "", strprint, mCol)

         Case gVatType.NoVat
            strprint = "|||รวมเป็นเงิน||||" & Format_Number(f101_data.GET_TOT_AMOUNT) & "" & VSP_NEW_LINE
            Call .AddTable(strformat, "", strprint, mCol)
      End Select

      dblStartY = .currentY
      blnPrintVoid = True
      
      If Len(f101_data.GET_ASSESS1_NAME) <> 0 Then
         blnPrintVoid = False
         strprint = "|||||||" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
         
         strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
         strprint = "|คณะกรรมการประเมินราคากลาง|||" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
         
         strprint = "|" & f101_data.GET_ASSESS1_NAME & "     " & f101_data.GET_ASSESS1_POS & "||ประธานกรรมการ|" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)

         strprint = "|" & f101_data.GET_ASSESS2_NAME & "     " & f101_data.GET_ASSESS2_POS & "||กรรมการ|" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)

         strprint = "|" & f101_data.GET_ASSESS3_NAME & "     " & f101_data.GET_ASSESS3_POS & "||กรรมการ|" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
      End If
      
      Select Case f101_data.GET_PROCURE_METHOD
         Case gProcureMethod.Quotation
            If Len(f101_data.GET_RECEIVE_CASE1_NAME) <> 0 Or _
               Len(f101_data.GET_RECEIVE_CASE2_NAME) <> 0 Then
               blnPrintVoid = False
               strformat = F101_DETAIL_FORMAT
               
               strprint = "|||||||" & VSP_NEW_LINE
               Call .AddTable(strformat, "", strprint, mCol)
               
               strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
               strprint = "|เจ้าหน้าที่รับซองฯ เปิดราคา|||" & VSP_NEW_LINE
               Call .AddTable(strformat, "", strprint, mCol)
               
               If Len(f101_data.GET_RECEIVE_CASE1_NAME) <> 0 Then
                  strprint = "|" & f101_data.GET_RECEIVE_CASE1_NAME & "     " & f101_data.GET_RECEIVE_CASE1_POS & "||ผู้รับซองเปิดราคา คนที่ 1|" & VSP_NEW_LINE
                  Call .AddTable(strformat, "", strprint, mCol)
               End If
               
               If Len(f101_data.GET_RECEIVE_CASE2_NAME) <> 0 Then
                  strprint = "|" & f101_data.GET_RECEIVE_CASE2_NAME & "     " & f101_data.GET_RECEIVE_CASE2_POS & "||ผู้รับซองเปิดราคา คนที่ 2|" & VSP_NEW_LINE
                  Call .AddTable(strformat, "", strprint, mCol)
               End If
            End If
            
            If Len(f101_data.GET_COMMITTEE1_NAME) <> 0 Or _
               Len(f101_data.GET_COMMITTEE2_NAME) <> 0 Or _
               Len(f101_data.GET_COMMITTEE3_NAME) <> 0 Then
               blnPrintVoid = False
               
               strformat = F101_DETAIL_FORMAT
               strprint = "|||||||" & VSP_NEW_LINE
               Call .AddTable(strformat, "", strprint, mCol)
               
               strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
               strprint = "|คณะกรรมการเปิดซองสอบราคา|||" & VSP_NEW_LINE
               Call .AddTable(strformat, "", strprint, mCol)
               
               If Len(f101_data.GET_COMMITTEE1_NAME) <> 0 Then
                  strprint = "|" & f101_data.GET_COMMITTEE1_NAME & "     " & f101_data.GET_COMMITTEE1_POS & "||ประธานกรรมการ|" & VSP_NEW_LINE
                  Call .AddTable(strformat, "", strprint, mCol)
               End If
               
               If Len(f101_data.GET_COMMITTEE2_NAME) <> 0 Then
                  strprint = "|" & f101_data.GET_COMMITTEE2_NAME & "     " & f101_data.GET_COMMITTEE2_POS & "||กรรมการ|" & VSP_NEW_LINE
                  Call .AddTable(strformat, "", strprint, mCol)
               End If
               
               If Len(f101_data.GET_COMMITTEE3_NAME) <> 0 Then
                  strprint = "|" & f101_data.GET_COMMITTEE3_NAME & "     " & f101_data.GET_COMMITTEE3_POS & "||กรรมการ|" & VSP_NEW_LINE
                  Call .AddTable(strformat, "", strprint, mCol)
               End If
            End If

         Case gProcureMethod.Tender
            blnPrintVoid = False
            
            strformat = F101_DETAIL_FORMAT
            strprint = "|||||||" & VSP_NEW_LINE
            Call .AddTable(strformat, "", strprint, mCol)
            
            strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
            strprint = "|คณะกรรมการประกวดราคา|||" & VSP_NEW_LINE
            Call .AddTable(strformat, "", strprint, mCol)
            
            strprint = "|" & f101_data.GET_TENDER1_NAME & "     " & f101_data.GET_TENDER1_POS & "||" & f101_data.GetTenderResDesc(f101_data.GET_TENDER1_RES) & "|" & VSP_NEW_LINE
            Call .AddTable(strformat, "", strprint, mCol)
            
            strprint = "|" & f101_data.GET_TENDER2_NAME & "     " & f101_data.GET_TENDER2_POS & "||" & f101_data.GetTenderResDesc(f101_data.GET_TENDER2_RES) & "|" & VSP_NEW_LINE
            Call .AddTable(strformat, "", strprint, mCol)
            
            strprint = "|" & f101_data.GET_TENDER3_NAME & "     " & f101_data.GET_TENDER3_POS & "||" & f101_data.GetTenderResDesc(f101_data.GET_TENDER3_RES) & "|" & VSP_NEW_LINE
            Call .AddTable(strformat, "", strprint, mCol)
            
            If Len(f101_data.GET_TENDER4_NAME) <> 0 Then
               strprint = "|" & f101_data.GET_TENDER4_NAME & "     " & f101_data.GET_TENDER4_POS & "||" & f101_data.GetTenderResDesc(f101_data.GET_TENDER4_RES) & "|" & VSP_NEW_LINE
               Call .AddTable(strformat, "", strprint, mCol)
            End If
            
            If Len(f101_data.GET_TENDER5_NAME) <> 0 Then
               strprint = "|" & f101_data.GET_TENDER5_NAME & "     " & f101_data.GET_TENDER5_POS & "||" & f101_data.GetTenderResDesc(f101_data.GET_TENDER5_RES) & "|" & VSP_NEW_LINE
               Call .AddTable(strformat, "", strprint, mCol)
            End If
            
            If Len(f101_data.GET_TENDER6_NAME) <> 0 Then
               strprint = "|" & f101_data.GET_TENDER6_NAME & "     " & f101_data.GET_TENDER6_POS & "||" & f101_data.GetTenderResDesc(f101_data.GET_TENDER6_RES) & "|" & VSP_NEW_LINE
               Call .AddTable(strformat, "", strprint, mCol)
            End If
            
            If Len(f101_data.GET_TENDER7_NAME) <> 0 Then
               strprint = "|" & f101_data.GET_TENDER7_NAME & "     " & f101_data.GET_TENDER7_POS & "||" & f101_data.GetTenderResDesc(f101_data.GET_TENDER7_RES) & "|" & VSP_NEW_LINE
               Call .AddTable(strformat, "", strprint, mCol)
            End If
      End Select
      
      strprint = "|||||||" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol)
      
      If Len(f101_data.GET_REMARK1) <> 0 Then
         blnPrintVoid = False

         strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
         strprint = "|" & f101_data.GET_REMARK1 & "|||" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
      End If

      If Len(f101_data.GET_REMARK2) <> 0 Then
         blnPrintVoid = False

         strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
         strprint = "|" & f101_data.GET_REMARK2 & "|||" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
      End If

      If Len(f101_data.GET_REMARK3) <> 0 Then
         blnPrintVoid = False

         strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
         strprint = "|" & f101_data.GET_REMARK3 & "|||" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
      End If

      If Len(f101_data.GET_REMARK4) <> 0 Then
         blnPrintVoid = False

         strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
         strprint = "|" & f101_data.GET_REMARK4 & "|||" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
      End If

      If Len(f101_data.GET_REMARK5) <> 0 Then
         blnPrintVoid = False

         strformat = "^18|<42|^10|<20|^10" & VSP_NEW_LINE
         strprint = "|" & f101_data.GET_REMARK5 & "|||" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
      End If

      If blnPrintVoid Then
         strformat = F101_DETAIL_FORMAT
         strprint = "|||||||" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
      End If

      strformat = F101_DETAIL_FORMAT
      Call DrawLineVerticalSpecial(mVSP, mCol, strformat, 2, dblStartY, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strformat, 3, dblStartY, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strformat, 7, dblStartY, .currentY)

      dblTextHeightRow = 0
      strformat = F101_DETAIL_FORMAT
      strprint = "|||||||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeightRow)
      Do While CheckNotExceedPage(mVSP, dblTextHeightRow + dblTextHeightTotalUnit + mTextHeight1 + mTextHeight2)
         strformat = F101_DETAIL_FORMAT
         strprint = "|||||||" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol)
      Loop

      .TableBorder = tbBox

      strformat = "^20|<80" & VSP_NEW_LINE
      strprint = "|รวมทั้งสิ้น  " & Format_Number(f101_data.GET_ROW_COUNT, 0) & "  รายการ  จำนวน  " & Format_Number(f101_data.GET_TOT_LIST, 0, , True) & "  หน่วย" & Space$(10) & "เป็นเงิน  " & Format_Number(f101_data.GET_TOT_AMOUNT) & "  บาท"
      Call .AddTable(strformat, "", strprint, mCol)

      .TableBorder = tbNone

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTableDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintTableDetail", gErrhandler.LastErrMsg
End Sub

Private Sub DrawLineStrikethrough(x1_1 As Double, x1_2 As Double, x2_1 As Double, x2_2 As Double, adjustY As Double)
On Error GoTo ErrHandle

   Dim intPenWidth As Integer

   With mVSP

      intPenWidth = .PenWidth
      .PenWidth = 10
      
      Call .DrawLine(.MarginLeft + x1_1, .currentY - adjustY, .MarginLeft + x1_2, .currentY - adjustY)
      
      .PenWidth = intPenWidth
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawLineStrikethrough")
   Err.Raise gErrhandler.LastErrNo, "DrawLineStrikethrough", gErrhandler.LastErrMsg
End Sub

