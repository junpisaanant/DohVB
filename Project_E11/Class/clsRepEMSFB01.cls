VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRepEMSFB01"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRptEMSFB01"
Private Const SCREEN_ID = "EMSSB01"
Private Const TITLE_NAME = "ใบเบิกของ"

Private Const ORG_TITLE_NAME = "กรมทางหลวง"

Private Const REPORT_ORIENTATION = orPortrait

Private Const REPORT_HEADER_FORMAT As String = "<35|^30|<5|<10|^20" & VSP_NEW_LINE
Private Const REPORT_HEADER_FORMAT_L2 As String = "<5|<60|<5|<10|^20" & VSP_NEW_LINE
Private Const REPORT_HEADER_FORMAT_L3 As String = "<5|<60|<5|<20|^10" & VSP_NEW_LINE
Private Const REPORT_HEADER_FORMAT_L4 As String = "<5|<95" & VSP_NEW_LINE
Private Const REPORT_HEADER_FORMAT_L5 As String = "<10|<40|<50" & VSP_NEW_LINE
Private Const REPORT_HEADER_FORMAT_UNDERLINE As String = "<40|>60" & VSP_NEW_LINE

Private Const F20_HEADER_FORMAT As String = "^5|^8|^7|^36|^22|^22" & VSP_NEW_LINE
Private Const F20_HEADER_FORMAT_L2 As String = "^5|^8|^7|^36|^11|^11|^11|^11" & VSP_NEW_LINE
Private Const F20_DETAIL_FORMAT As String = "^5|>8|<7|<36|>11|>11|>11|>11" & VSP_NEW_LINE
Private Const F20_SUMMARY_FORMAT As String = "^5|^8|^7|^36|^11|>11|^11|>11" & VSP_NEW_LINE

Private Const END_PAGE_FORMAT_L1 As String = "<50|<50" & VSP_NEW_LINE
Private Const END_PAGE_FORMAT_L1_2 As String = "^50|^50" & VSP_NEW_LINE
Private Const END_PAGE_FORMAT_L2 As String = "^60|<40" & VSP_NEW_LINE
Private Const END_PAGE_FORMAT_L2_2 As String = "^60|<10|<30" & VSP_NEW_LINE
Private Const END_PAGE_FORMAT_L3 As String = "^5|^9|^11|^7|^10|^8|^10|<40" & VSP_NEW_LINE
Private Const END_PAGE_FORMAT_L3_2 As String = "^5|^9|^11|^7|^10|^8|>10|<40" & VSP_NEW_LINE
Private Const END_PAGE_FORMAT_L4 As String = "^11|<18|^13|<8|^50" & VSP_NEW_LINE
Private Const END_PAGE_FORMAT_L4_2 As String = "^11|^18|^13|^8|<50" & VSP_NEW_LINE
Private Const END_PAGE_FORMAT_L5 As String = "^11|<31|^8|<50" & VSP_NEW_LINE
Private Const END_PAGE_FORMAT_UNDER_LINE As String = "<50|>50" & VSP_NEW_LINE

Private Const F20_FIXLINE As Integer = 10
Private Const ADJUST_UNDERLINE As Integer = 50

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1

Private f20_service As clsF20_DAO
Private f20_data As clsF20_DTO

Private mCArray As CgrdArray

Private mPrintDetailComplete As Boolean
Private mF20_ID As String
Private mCol() As Long

Private textHeigth As Double

Private backUpFontName As String
Private backUpFontSize As Integer
Private backUpFontBold As Boolean
Private backUpTableBoarder As TableBorderSettings

Public Property Let SET_F20_ID(value As String)
   mF20_ID = value
End Property

Public Property Let SET_VSP(ByVal value As SVSP)
   Set mVSP = value
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set f20_service = New clsF20_DAO
   Set f20_data = New clsF20_DTO
   
   Set mCArray = New CgrdArray
   
   Call mCArray.init(REPEMSFB01_DETAIL.COL_COUNT)
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Call mCArray.Clear
   
   Set f20_service = Nothing
   Set f20_data = Nothing
   
   Set mCArray = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Public Function Previews(retCode As Long) As Boolean
On Error GoTo ErrHandle
   
   Previews = False
   
   If mVSP Is Nothing Then GoTo BEFORE_EXIT
   If Not RepEMSFB01(retCode) Then GoTo BEFORE_EXIT
   If Not Operate() Then GoTo BEFORE_EXIT
   
   Previews = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   
   If mVSP.CurrentPage = 1 Then Call PrintReportHeader
   If Not mPrintDetailComplete Then Call PrintColumnHeader
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   
   Call DrawLineHorizonSpecial(mVSP, mCol, F20_HEADER_FORMAT, 1, 6)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Function RepEMSFB01(retCode As Long) As Boolean
On Error GoTo ErrHandle
   
   RepEMSFB01 = False
   
   Call mCArray.Clear
   
   f20_data.SET_F20_ID = mF20_ID
   
   If Not f20_service.RepEMSFB01(f20_data) Then GoTo BEFORE_EXIT
   
   Set mCArray = f20_data.GET_F20_ARRAY
   
   RepEMSFB01 = True

BEFORE_EXIT:
   retCode = f20_data.GET_RET_CODE
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB01")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB01", gErrhandler.LastErrMsg
End Function

Private Function Operate() As Boolean
On Error GoTo ErrHandle
   
   Operate = False
   
   With mVSP
   
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT - 250
      .MarginRight = G_MARGINRIGHT - 250
      
      .Orientation = REPORT_ORIENTATION

      Call .StartDoc(True)
      
      textHeigth = 0

      Call PrintDetail
      
      Call PrintSummary(True) 'Calculate Summary
      If Not CheckNotExceedPage(mVSP, textHeigth) Then
         Call .NewPage
      End If
      
      Call PrintSummary
      
      textHeigth = 0
      
      Call PrintEndPage(True) 'Calculate End Page
      Call CalTable(mVSP, mCol, END_PAGE_FORMAT_UNDER_LINE, "|", textHeigth)
      If Not CheckNotExceedPage(mVSP, textHeigth) Then
         Call .NewPage
      End If
      
      Call PrintEndPage
      
      .TableBorder = tbNone
      
      Call .AddTable(END_PAGE_FORMAT_UNDER_LINE, "", "|", mCol, , , , , , True)
      
      Call .EndDoc
      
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
   
   Dim printData As String
   Dim printFormat As String
   
   Dim afterCurrY As Double
   Dim beforeCurrY As Double
   
   Call BackUpProperty
   
   With mVSP
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbNone
      
      printData = "พ.20" & "|" & ORG_TITLE_NAME & "||ใบเบิกเลขที่|" & f20_data.GET_F20_NO & VSP_NEW_LINE
      beforeCurrY = .currentY
      
      .StartTable
         Call .AddTable(REPORT_HEADER_FORMAT, "", printData, mCol, , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell("18", tcFontSize, 1, 2)
      .EndTable
      
      afterCurrY = .currentY
      .currentY = beforeCurrY + ADJUST_UNDERLINE
      printData = "|" & strDup(53, ".") & VSP_NEW_LINE
      Call .AddTable(REPORT_HEADER_FORMAT_UNDERLINE, "", printData, mCol, , , , , , True)
      .currentY = afterCurrY
      
      printData = "|" & TITLE_NAME & "||วันที่|" & ThaiShortDate(f20_data.GET_F20_DATE) & VSP_NEW_LINE
      beforeCurrY = .currentY
      
      .StartTable
         Call .AddTable(REPORT_HEADER_FORMAT, "", printData, mCol, , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell("16", tcFontSize, 1, 2)
      .EndTable
      
      afterCurrY = .currentY
      .currentY = beforeCurrY + ADJUST_UNDERLINE
      printData = "|" & strDup(53, ".") & VSP_NEW_LINE
      Call .AddTable(REPORT_HEADER_FORMAT_UNDERLINE, "", printData, mCol, , , , , , True)
      .currentY = afterCurrY
   
      printData = "จาก" & "|" & f20_data.GET_FROM_DESC & "||ประเภทสิ่งของ|" & f20_data.GET_PART_TYPE & VSP_NEW_LINE
      Call .AddTable(REPORT_HEADER_FORMAT_L2, "", printData, mCol, , , , , False, True)
      
      printData = "|" & VSP_NEW_LINE
      Call .AddTable(REPORT_HEADER_FORMAT_UNDERLINE, "", printData, mCol, , , , , , True)
      
      printData = "|" & f20_data.GET_ORG_ADDR & "||" & "อ้างถึง|" & VSP_NEW_LINE
      beforeCurrY = .currentY
      Call .AddTable(REPORT_HEADER_FORMAT_L2, "", printData, mCol, , , , , , True)
      afterCurrY = .currentY
      .currentY = beforeCurrY + ADJUST_UNDERLINE
      printData = "|" & strDup(65, ".") & VSP_NEW_LINE
      Call .AddTable(REPORT_HEADER_FORMAT_UNDERLINE, "", printData, mCol, , , , , , True)
      .currentY = afterCurrY
      
      printData = "|||" & "ใบสั่งซื้อเลขที่|" & VSP_NEW_LINE
      beforeCurrY = .currentY
      Call .AddTable(REPORT_HEADER_FORMAT_L2, "", printData, mCol, , , , , , True)
      afterCurrY = .currentY
      .currentY = beforeCurrY + ADJUST_UNDERLINE
      printData = "|" & strDup(55, ".") & VSP_NEW_LINE
      Call .AddTable(REPORT_HEADER_FORMAT_UNDERLINE, "", printData, mCol, , , , , , True)
      .currentY = afterCurrY
      
      printData = "|||" & "ใบสั่งจ่ายจากคลังเลขที่|" & VSP_NEW_LINE
      beforeCurrY = .currentY
      Call .AddTable(REPORT_HEADER_FORMAT_L3, "", printData, mCol, , , , , , True)
      afterCurrY = .currentY
      .currentY = beforeCurrY + ADJUST_UNDERLINE
      printData = "|" & strDup(40, ".") & VSP_NEW_LINE
      Call .AddTable(REPORT_HEADER_FORMAT_UNDERLINE, "", printData, mCol, , , , , , True)
      .currentY = afterCurrY
      
      printData = "เรียน" & "|" & f20_data.GET_INFORM & "|" & VSP_NEW_LINE
      Call .AddTable(REPORT_HEADER_FORMAT_L4, "", printData, mCol, , , , , , True)
   
      printData = "|" & "ข้าพเจ้าขอเบิกสิ่งของต่างๆ ตามรายการดังแจ้งข้างล่างนี้ เพื่อใช้ |" & f20_data.GET_PROCURE_REASON & VSP_NEW_LINE
      beforeCurrY = .currentY
      Call .AddTable(REPORT_HEADER_FORMAT_L5, "", printData, mCol, , , , , False, True)
      afterCurrY = .currentY
      .currentY = beforeCurrY + ADJUST_UNDERLINE
      printData = "|" & strDup(140, ".") & VSP_NEW_LINE
      Call .AddTable(REPORT_HEADER_FORMAT_UNDERLINE, "", printData, mCol, , , , , , True)
      .currentY = afterCurrY
      
      printData = "|" & VSP_NEW_LINE
      Call .AddTable(REPORT_HEADER_FORMAT_UNDERLINE, "", printData, mCol, , , , , , True)
      
   End With
   
   Call RollBackProperty
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReportHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintReportHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintColumnHeader()
On Error GoTo ErrHandle
   
   Dim printData As String

   Dim beforeCurrY As Double
   
   Call BackUpProperty
   
   With mVSP
   
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbColumns
      
      Call DrawLineHorizonSpecial(mVSP, mCol, F20_HEADER_FORMAT, 1, 6)
      
      beforeCurrY = .currentY
      
      printData = "ลำดับ|จำนวน|หน่วย|รายการสิ่งของ|ราคาประมาณ|ราคาจริง" & VSP_NEW_LINE
      Call .AddTable(F20_HEADER_FORMAT, "", printData, mCol(), , , , , , True)
      
      Call DrawLineHorizonSpecial(mVSP, mCol, F20_HEADER_FORMAT, 5, 6)
      
      printData = "ที่|| ||หน่วยละ|รวม|หน่วยละ|รวม" & VSP_NEW_LINE
      Call .AddTable(F20_HEADER_FORMAT_L2, "", printData, mCol(), , , , , , True)
      
      Call .DrawLine(.MarginLeft, beforeCurrY, .MarginLeft, .currentY)
      Call .DrawLine(.PageWidth - .MarginRight, beforeCurrY, .PageWidth - .MarginRight, .currentY)
      
      Call DrawLineHorizonSpecial(mVSP, mCol, F20_HEADER_FORMAT, 1, 6)
      
   End With
   
   Call RollBackProperty
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintColumnHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintColumnHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim j As Integer
   Dim printData As String
   Dim tmpHei As Double
   Dim beforeCurrY As Double
   
   tmpHei = textHeigth
   textHeigth = 0
   
   Call BackUpProperty
   
   With mVSP
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbColumns
      
      beforeCurrY = .currentY
      
      For i = 1 To mCArray.ItemCount
      
         printData = Format_Number(mCArray(i, REPEMSFB01_DETAIL.COL_F20_ORDER_NO), 0) & "|" & _
                     Format_Number(mCArray(i, REPEMSFB01_DETAIL.COL_QUANTITY), 0) & "|" & _
                     mCArray(i, REPEMSFB01_DETAIL.COL_UNIT_NAME) & "|" & _
                     mCArray(i, REPEMSFB01_DETAIL.COL_ORDER_DETAIL) & "|" & _
                     Format_Number(mCArray(i, REPEMSFB01_DETAIL.COL_QUOTATION_PRICE), 2, , True) & "|" & _
                     Format_Number(mCArray(i, REPEMSFB01_DETAIL.COL_TOT_QUOTATION_PRICE), 2, , True) & "|" & _
                     Format_Number(mCArray(i, REPEMSFB01_DETAIL.COL_REAL_PRICE), 2, , True) & "|" & _
                     Format_Number(mCArray(i, REPEMSFB01_DETAIL.COL_TOT_REAL_PRICE), 2, , True)
         
         Call CalTable(mVSP, mCol, F20_DETAIL_FORMAT, printData, textHeigth)
         
         If i = mCArray.ItemCount Then
            Call CalTable(mVSP, mCol, F20_DETAIL_FORMAT, "|||||||" & VSP_NEW_LINE, textHeigth)
            If Not CheckNotExceedPage(mVSP, tmpHei + textHeigth) Then
               Call .DrawLine(.MarginLeft, beforeCurrY, .MarginLeft, .currentY)
               Call .DrawLine(.PageWidth - .MarginRight, beforeCurrY, .PageWidth - .MarginRight, .currentY)
               
               Call .NewPage
               
               beforeCurrY = .currentY
            End If
         End If
         
         .StartTable
            Call .AddTable(F20_DETAIL_FORMAT, "", printData, mCol, , , , , False, True)
            For j = REPEMSFB01_DETAIL.COL_QUOTATION_PRICE To REPEMSFB01_DETAIL.COL_TOT_REAL_PRICE
               If val(mCArray(i, j)) > 99999999 Then
                  'Call .TableCell("9", tcFontSize, 1, j + 1)
               End If
            Next
         .EndTable
         
      Next
      
      mPrintDetailComplete = True
      
      Call .AddTable(F20_DETAIL_FORMAT, "", "|||||||" & VSP_NEW_LINE, mCol)
      
      For j = i To F20_FIXLINE
         Call .AddTable(F20_DETAIL_FORMAT, "", "|||||||" & VSP_NEW_LINE, mCol)
      Next
      
      Call .DrawLine(.MarginLeft, beforeCurrY, .MarginLeft, .currentY)
      Call .DrawLine(.PageWidth - .MarginRight, beforeCurrY, .PageWidth - .MarginRight, .currentY)
      
   End With
   
   Call RollBackProperty
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintSummary(Optional ByVal notPrint As Boolean = False)
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim printData As String
   
   Dim beforeCurrY As Double
   
   Dim sumQuantity As Double
   Dim SumQuotationPrice As Double
   Dim SumRealPrice As Double
   
   For i = 1 To mCArray.ItemCount
      sumQuantity = sumQuantity + val(UnFormat_Number(mCArray.data(i, REPEMSFB01_DETAIL.COL_QUANTITY), 0))
      SumQuotationPrice = SumQuotationPrice + val(UnFormat_Number(mCArray.data(i, REPEMSFB01_DETAIL.COL_TOT_QUOTATION_PRICE)))
      SumRealPrice = SumRealPrice + val(UnFormat_Number(mCArray.data(i, REPEMSFB01_DETAIL.COL_TOT_REAL_PRICE)))
   Next
   
   Call BackUpProperty
   
   With mVSP
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbColumns
      
      printData = "|||รวมทั้งสิ้น " & Format_Number(mCArray.ItemCount, 0, , True) & _
                  " รายการ จำนวน " & Format_Number(sumQuantity, 0, , True) & " หน่วย" & _
                  "|รวม|" & Format_Number(SumQuotationPrice, , , True) & _
                  "|รวม|" & Format_Number(SumRealPrice, , , True) & VSP_NEW_LINE
      beforeCurrY = .currentY
      
      If Not notPrint Then
         .StartTable
            Call .AddTable(F20_SUMMARY_FORMAT, "", printData, mCol, , , , , False, True)
            If val(SumQuotationPrice) > 99999999 Then
               'Call .TableCell("9", tcFontSize, 1, 6)
            End If
            If val(SumRealPrice) > 99999999 Then
               'Call .TableCell("9", tcFontSize, 1, 8)
            End If
         .EndTable
         
         Call .DrawLine(.MarginLeft, beforeCurrY, .MarginLeft, .currentY)
         Call .DrawLine(.PageWidth - .MarginRight, beforeCurrY, .PageWidth - .MarginRight, .currentY)
         
         Call DrawLineHorizonSpecial(mVSP, mCol, F20_HEADER_FORMAT, 1, 6)
      Else
         Call CalTable(mVSP, mCol, F20_SUMMARY_FORMAT, printData, textHeigth)
      End If
      
   End With
   
   Call RollBackProperty

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSummary")
   Err.Raise gErrhandler.LastErrNo, "PrintSummary", gErrhandler.LastErrMsg
End Sub

Private Sub PrintEndPage(Optional ByVal noPrint As Boolean = False)
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim printData As String
   
   Dim afterCurrY As Double
   Dim beforeCurrY As Double
   Dim startCurrY As Double
   
   Call BackUpProperty
   
   With mVSP
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbColumns
      
      startCurrY = .currentY
      
'Table2
      
      Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_L1_2, 1, 2)
      printData = "ได้ตรวจสอบในคลังพัสดุของแขวงฯ แล้ว ไม่มีสิ่งของตามรายการ" & "|" & "ได้ตรวจสอบพัสดุของสำนักทางหลวง, แขวงฯ / หน่วยงาน" & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L1, "", printData, mCol, , , , , , True)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L1, printData, textHeigth)
      End If
      
      printData = "ที่เบิกข้างต้น" & "|" & "ในสังกัดแล้ว ไม่มีสิ่งของตามรายการที่เบิกข้างต้น" & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L1, "", printData, mCol, , , , , , True)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L1, printData, textHeigth)
      End If
      
      printData = "ลงชื่อ  " & strDup(100, ".") & "|ลงชื่อ  " & strDup(100, ".") & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L1_2, "", printData, mCol, , , , , , True)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L2, printData, textHeigth)
      End If
      
      printData = "(หัวหน้างานพัสดุแขวงฯ)|(หัวหน้างานพัสดุสน.ทล./ศูนย์)"
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L1_2, "", printData, mCol, , , , , , True)
         Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_L1_2, 1, 2)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L2, printData, textHeigth)
      End If
      
'Table 3
      
      Dim tbBD As Integer
      Dim tmpData As String
      Dim calData() As String
      
      tmpData = f20_data.GET_CONSIGN_ADDR
      If tmpData = "" Then
         tmpData = Space$(1)
      End If
      
      tbBD = .TableBorder
      
      Call CalText(mVSP, END_PAGE_FORMAT_L2_2, tmpData, 3, calData)

      If UBound(calData) > 0 Then
         For i = 1 To UBound(calData) - 1
            tmpData = tmpData & calData(i)
         Next
      Else
         tmpData = Space$(1)
      End If
      
      beforeCurrY = .currentY
      printData = "รหัสบัญชี|สถานที่ส่งของ " & calData(0) & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L2, "", printData, mCol, , , , , , True)
         afterCurrY = .currentY
         .currentY = beforeCurrY + ADJUST_UNDERLINE
         printData = "|" & strDup(18, " ") & strDup(77, ".") & VSP_NEW_LINE
         Call .AddTable(END_PAGE_FORMAT_L2, "", printData, mCol, , , , , , True)
         .currentY = afterCurrY
         Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_L2, 1, 1)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L2, printData, textHeigth)
      End If
        
      Call CalText(mVSP, END_PAGE_FORMAT_L3, tmpData, 8, calData)

      If UBound(calData) > 0 Then
         For i = 1 To UBound(calData) - 1
            tmpData = tmpData & calData(i)
         Next
      Else
         tmpData = Space$(1)
      End If

      beforeCurrY = .currentY
      printData = "งาน|กองเจ้าของ|หมวดรายจ่าย|บัญชีย่อย|สน.ทล.,แขวง|ท้องที่|จำนวนเงิน|" & calData(0) & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L3, "", printData, mCol, , , , , , True)
         afterCurrY = .currentY
         .currentY = beforeCurrY + ADJUST_UNDERLINE
         printData = "|||||||" & strDup(95, ".") & VSP_NEW_LINE
         Call .AddTable(END_PAGE_FORMAT_L3, "", printData, mCol, , , , , , True)
         .currentY = afterCurrY
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L3, printData, textHeigth)
      End If

      Call CalText(mVSP, END_PAGE_FORMAT_L3, tmpData, 8, calData)

      If UBound(calData) > 0 Then
         For i = 1 To UBound(calData) - 1
            tmpData = tmpData & calData(i)
         Next
      Else
         tmpData = Space$(1)
      End If

      beforeCurrY = .currentY
      printData = "|งบประมาณ||||||" & calData(0) & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L3, "", printData, mCol, , , , , , True)
         afterCurrY = .currentY
         .currentY = beforeCurrY + ADJUST_UNDERLINE
         .TableBorder = tbNone
         printData = "|||||||" & strDup(95, ".") & VSP_NEW_LINE
         Call .AddTable(END_PAGE_FORMAT_L3, "", printData, mCol, , , , , , True)
         .currentY = afterCurrY
         .TableBorder = tbBD
         Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_L2, 1, 1)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L3, printData, textHeigth)
      End If
      
      Call CalText(mVSP, END_PAGE_FORMAT_L3, tmpData, 8, calData)
      
      If UBound(calData) > 0 Then
   
         For i = 0 To UBound(calData) - 1
            beforeCurrY = .currentY
            printData = "|||||||" & calData(i) & VSP_NEW_LINE
            If Not noPrint Then
               Call .AddTable(END_PAGE_FORMAT_L3_2, "", printData, mCol, , , , , , True)
               afterCurrY = .currentY
               .currentY = beforeCurrY + ADJUST_UNDERLINE
               .TableBorder = tbNone
               printData = "|||||||" & strDup(95, ".") & VSP_NEW_LINE
               Call .AddTable(END_PAGE_FORMAT_L3_2, "", printData, mCol, , , , , , True)
               .currentY = afterCurrY
               .TableBorder = tbBD
            Else
               Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L3_2, printData, textHeigth)
            End If
         Next
         
         Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_UNDER_LINE, 1, 2)
      Else
         beforeCurrY = .currentY
         printData = "|||||||" & tmpData & VSP_NEW_LINE
         If Not noPrint Then
            Call .AddTable(END_PAGE_FORMAT_L3_2, "", printData, mCol, , , , , , True)
            Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_UNDER_LINE, 1, 2)
            afterCurrY = .currentY
            .currentY = beforeCurrY + ADJUST_UNDERLINE
            .TableBorder = tbNone
            printData = "|||||||" & strDup(95, ".") & VSP_NEW_LINE
            Call .AddTable(END_PAGE_FORMAT_L3_2, "", printData, mCol, , , , , , True)
            .currentY = afterCurrY
            .TableBorder = tbBD
         Else
            Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L3_2, printData, textHeigth)
         End If
      End If
      
'Table 4
      
      printData = "หน่วยงาน" & "|" & "รายการ" & "|" & "ลายเซ็น" & "|" & _
                  "วันที่" & "|" & "ยอดคงเหลือประมาณ " & strDup(80, ".") & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L4_2, "", printData, mCol, , , , , False, True)
         afterCurrY = .currentY
         Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_UNDER_LINE, 1, 1)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L4_2, printData, textHeigth)
      End If
   
      printData = "|" & "1. ได้รับเมื่อ" & "||" & "หมายเหตุ " & strDup(100, ".") & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L5, "", printData, mCol, , , , , False, True)
         Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_L5, 2, 3)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L5, printData, textHeigth)
      End If

      printData = "สำนักทางหลวง|" & "2. ลงบัญชีประจำงวด" & "|||" & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L4, "", printData, mCol, , , , , , True)
         Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_L5, 2, 3)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L4, printData, textHeigth)
      End If

      printData = "|" & "3. อนุมัติ" & "|||" & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L4, "", printData, mCol, , , , , , True)
         Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_UNDER_LINE, 1, 1)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L4, printData, textHeigth)
      End If

      printData = "|" & "4. ได้รับเมื่อ" & "||" & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L5, "", printData, mCol, , , , , , True)
         Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_L5, 2, 3)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L5, printData, textHeigth)
      End If
      
      printData = "กองเจ้าสังกัด|" & "5. ลงบัญชีประจำงวด" & "|||" & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L4, "", printData, mCol, , , , , , True)
         Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_L5, 2, 3)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L4, printData, textHeigth)
      End If
      
      printData = "|" & "6. อนุมัติ" & "|||" & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L4, "", printData, mCol, , , , , , True)
         Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_UNDER_LINE, 1, 1)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L4, printData, textHeigth)
      End If
   
      printData = "กองการพัสดุ|" & "7. งานควบคุมมาตรฐานได้รับเมื่อ" & "||ลงชื่อ  " & strDup(105, ".") & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L5, "", printData, mCol, , , , , , True)
         Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_L5, 2, 3)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L5, printData, textHeigth)
      End If
      
      printData = "|" & "8. งานจัดหาได้รับเมื่อ" & "||ตำแหน่ง  " & strDup(100, ".") & VSP_NEW_LINE
      If Not noPrint Then
         Call .AddTable(END_PAGE_FORMAT_L5, "", printData, mCol, , , , , , True)
         
         Call .DrawLine(.MarginLeft, startCurrY, .MarginLeft, .currentY)
         Call .DrawLine(.PageWidth - .MarginRight, startCurrY, .PageWidth - .MarginRight, .currentY)
      
         Call DrawLineHorizonSpecial(mVSP, mCol, END_PAGE_FORMAT_UNDER_LINE, 1, 2)
      Else
         Call CalTable(mVSP, mCol, END_PAGE_FORMAT_L5, printData, textHeigth)
      End If
      
   End With
   
   Call RollBackProperty
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintEndPage")
   Err.Raise gErrhandler.LastErrNo, "PrintEndPage", gErrhandler.LastErrMsg
End Sub

Private Sub BackUpProperty()
On Error GoTo ErrHandle
   
   With mVSP
   
      backUpFontName = .FontName
      backUpFontSize = .FontSize
      backUpFontBold = .FontBold
      backUpTableBoarder = .TableBorder
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "BackUpProperty")
   Err.Raise gErrhandler.LastErrNo, "BackUpProperty", gErrhandler.LastErrMsg
End Sub

Private Sub RollBackProperty()
On Error GoTo ErrHandle
   
   With mVSP
   
      .FontName = backUpFontName
      .FontSize = backUpFontSize
      .FontBold = backUpFontBold
      .TableBorder = backUpTableBoarder
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RollBackProperty")
   Err.Raise gErrhandler.LastErrNo, "RollBackProperty", gErrhandler.LastErrMsg
End Sub

Private Function strDup(pAmount As Long, dup As String) As String
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim s As String
   
   For i = 1 To pAmount
      s = s & dup
   Next
   
   strDup = s
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "StrDup")
   Err.Raise gErrhandler.LastErrNo, "StrDup", gErrhandler.LastErrMsg
End Function
