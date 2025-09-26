VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRepEMSFB07"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRptEMSFB07"
Private Const SCREEN_ID = "EMSSB14"
Private Const TITLE_NAME_P = "แบบแจ้งสงวนสิทธิ์การเรียกค่าปรับตามสัญญาซื้อขาย/ใบสั่งซื้อ"
Private Const TITLE_NAME_S = "แบบแจ้งสงวนสิทธิ์การเรียกค่าปรับตามสัญญาจ้าง/ใบสั่งจ้าง"

Private Const SUPPLIER_TYPE_S As String = "S"
Private Const SUPPLIER_TYPE_C As String = "C"

Private Const REPORT_HEADER_FORMAT_L1 As String = "^85|<15" & VSP_NEW_LINE
Private Const REPORT_HEADER_FORMAT_L2 As String = "^85|<5|<10" & VSP_NEW_LINE
Private Const REPORT_HEADER_FORMAT_L3 As String = "^10|^80|^10" & VSP_NEW_LINE
Private Const REPORT_HEADER_FORMAT_L4 As String = "<3|<25|<32|<40" & VSP_NEW_LINE
Private Const REPORT_HEADER_FORMAT_L5 As String = "^50|^5|^8|^6|^18|^5|^8" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_H1 As String = "<8|<92" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_H2 As String = "<8|<22|^41|^7|^22" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_M1_S As String = "<12|<33|^55" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M2_S As String = "^44|^7|^5|>44" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M3_S As String = "<10|^4|^5|^14|^5|^7|<10|^45" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M4_S As String = "^38|^7|^5|<19|<8|^4|^5|^14" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M6_S As String = "<16|^84" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M7_S As String = "<48|^7|^5|<40" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_M5 As String = "^5|^7|<88" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_M1_C As String = "<12|<33|^5|^7|^43" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M2_C As String = "^56|>44" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M3_C As String = "<10|^4|^5|^14|^5|^7|<10|^5|<7|^33" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M4_C As String = "^50|<19|<8|^4|^5|^14" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M6_C As String = "<16|^5|^7|^72" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M7_C As String = "<60|<40" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_S1_S As String = "<12|<50|^38" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_S2_S As String = "^35|^7|^5|<12|^30|<5|>6" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_S1_C As String = "<12|<50|^5|^7|^26" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_S2_C As String = "^47|<12|^30|<5|>6" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_S3 As String = "^5|^8|^6|^16|^5|^8|^9|^8|^6|^16|^5|^8" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_S4 As String = "^5|^10|<4|>7|^30|<5|^39" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_L1 = "^12|<88" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_L2 = "<70|<30" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_L3 = "<5|<65|<30" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_L4 = "<40|^6|^30|<24" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_L5 = ">46|^30|<24" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_L6 = "<40|^5|^8|^6|^18|^5|^8|<10" & VSP_NEW_LINE

Private Const FIX_LOGO_LEFT As Integer = 5175
Private Const FONT_SIZE_EX As Integer = 8
Private Const ADJUST_DETAIL_SIZE As Integer = 2
Private Const ADJUST_UNDERLINE As Integer = 100
Private Const ADJUST_FROM_LOGO_TOP As Integer = 180
Private Const ADJUST_FROM_LOGO_BOTTOM As Integer = 960

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1

Private f141_service As clsF140_141_DAO
Private f141_data As clsF140_141_DTO

Private mF141_ID As String
Private mCol() As Long

Private backUpFontName As String
Private backUpFontSize As Integer
Private backUpFontBold As Boolean
Private backUpTableBoarder As TableBorderSettings

Public Property Let SET_F141_ID(value As String)
   mF141_ID = value
End Property

Public Property Let SET_VSP(ByVal value As SVSP)
   Set mVSP = value
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set f141_service = New clsF140_141_DAO
   Set f141_data = New clsF140_141_DTO
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Set f141_service = Nothing
   Set f141_data = Nothing
   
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
   If Not RepEMSFB07(retCode) Then GoTo BEFORE_EXIT
   If Not Operate() Then GoTo BEFORE_EXIT
   
   Previews = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function RepEMSFB07(retCode As Long) As Boolean
On Error GoTo ErrHandle
   
   RepEMSFB07 = False
   
   f141_data.SET_F141_ID = mF141_ID
   
   If Not f141_service.RepEMSFB07(f141_data) Then GoTo BEFORE_EXIT
   
   RepEMSFB07 = True

BEFORE_EXIT:
   retCode = f141_data.GET_RET_CODE
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB07")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB07", gErrhandler.LastErrMsg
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
      .Orientation = orPortrait
      
      .PaperSize = pprA4
      
      Call .StartDoc(True)
       
      Call PrintReportHeader
      Call PrintDetail
      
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
   Dim beforeCurrentY As Double

   Call BackUpProperty
   
   With mVSP
      
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      
      Call .DrawPicture(LoadResPicture("KRUT", vbResBitmap), FIX_LOGO_LEFT, G_MARGINTOP, 1600, 1900)
      
      .currentY = G_MARGINTOP + ADJUST_FROM_LOGO_TOP
      
      printData = "|พ. 1-41" & VSP_NEW_LINE
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
         printData = "|พ. 1-43" & VSP_NEW_LINE
      End If
      Call .AddTable(REPORT_HEADER_FORMAT_L1, "", printData, mCol)
      
      printData = "|กรมทางหลวง" & VSP_NEW_LINE
      Call .AddTable(REPORT_HEADER_FORMAT_L1, "", printData, mCol)
      
      printData = "|เริ่มใช้|  มี.ค. 33" & VSP_NEW_LINE
      Call .AddTable(REPORT_HEADER_FORMAT_L2, "", printData, mCol)

      .currentY = .currentY + ADJUST_FROM_LOGO_BOTTOM
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP
      
      printData = "|" & TITLE_NAME_P & "|" & VSP_NEW_LINE
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
         printData = "|" & TITLE_NAME_S & "|" & VSP_NEW_LINE
      End If
      Call .AddTable(REPORT_HEADER_FORMAT_L3, "", printData, mCol)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL + ADJUST_DETAIL_SIZE
      .FontBold = G_FONTBOLDDETAIL
      
      .FreeLine
      beforeCurrentY = .currentY
      
      printData = "ที่  |" & f141_data.GET_F141_NO & "||" & VSP_NEW_LINE
      
      Call .StartTable
      Call .AddTable(REPORT_HEADER_FORMAT_L4, "", printData, mCol)
      Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2)
      Call .EndTable
      
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      
      .currentY = beforeCurrentY
      
      printData = "|||" & gUser.org_name & "  " & gUser.Org_SHORT_ADDR & VSP_NEW_LINE
      Call .AddTable_MAdj(REPORT_HEADER_FORMAT_L4, printData, mCol, "|||0.9")
      
      .currentY = beforeCurrentY
      .FreeLine
      .currentY = .currentY - ADJUST_UNDERLINE
      .penStyle = psDot
      
      Call DrawLineHorizonSpecial(mVSP, mCol, REPORT_HEADER_FORMAT_L4, 4, 4)
      
      .FreeLine
      
      Call DrawLineHorizonSpecial(mVSP, mCol, REPORT_HEADER_FORMAT_L4, 4, 4)
      
      .FreeLine
      
      Call DrawLineHorizonSpecial(mVSP, mCol, REPORT_HEADER_FORMAT_L4, 4, 4)
      
      .penStyle = psSolid
      .currentY = .currentY + ADJUST_UNDERLINE
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL + ADJUST_DETAIL_SIZE
      .FontBold = G_FONTBOLDDETAIL
      
      .FreeLine
      
      printData = "|วันที่|" & Format_Number(f141_data.GET_F141_DAY, 0, , True) & _
                  "|เดือน |" & f141_data.GET_F141_MONTH & _
                  "|พ.ศ. |" & f141_data.GET_F141_YEAR & VSP_NEW_LINE
      Call .AddTable(REPORT_HEADER_FORMAT_L5, "", printData, mCol)

      .currentY = .currentY - ADJUST_UNDERLINE
      .penStyle = psDot
      .FontSize = G_FONTSIZEDETAIL + G_FONTSIZEDETAIL
      
      Call DrawLineHorizonSpecial(mVSP, mCol, REPORT_HEADER_FORMAT_L5, 3, 3)
      Call DrawLineHorizonSpecial(mVSP, mCol, REPORT_HEADER_FORMAT_L5, 5, 5)
      Call DrawLineHorizonSpecial(mVSP, mCol, REPORT_HEADER_FORMAT_L5, 7, 7)
      
      .FontSize = G_FONTSIZEDETAIL

      .penStyle = psSolid
      .currentY = .currentY + ADJUST_UNDERLINE
      
      .FreeLine
      
   End With
   
   Call RollBackProperty

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail()
On Error GoTo ErrHandle

   Dim printData As String
   Dim printFormat As String
   Dim calData() As String
   
   Dim exName As String
   Dim exFormat As String
   Dim exCalData() As String
   
   Dim i As Integer
   Dim beforeCurrentY As Double
   
   Dim blnAdjustFont As Boolean
   Dim blnSupplierS As Boolean
   Dim blnSupplierC As Boolean

   Select Case f141_data.GET_SUPPLIER_TYPE
      Case SUPPLIER_TYPE_S
         blnSupplierS = True
         
      Case SUPPLIER_TYPE_C
         blnSupplierC = True
         
      Case Else
         Call MsgBox("Supplier Type is not 'S' or 'C'", vbCritical, MSG_TITLE_CRITICAL)
         GoTo BEFORE_EXIT
   End Select
   
   Call BackUpProperty
   
   With mVSP
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL + ADJUST_DETAIL_SIZE
      .FontBold = G_FONTBOLDDETAIL
      
      printData = "เรื่อง|" & f141_data.GET_F141_SUBJECT & VSP_NEW_LINE
      Call .AddTable_MAdj(DETAIL_FORMAT_H1, printData, mCol, "|0.9")
      
      printData = "เรียน|" & f141_data.GET_F141_INFORM & VSP_NEW_LINE
      Call .AddTable_MAdj(DETAIL_FORMAT_H1, printData, mCol, "|0.9")


      printData = "อ้างถึง|สัญญาซื้อขาย/ใบสั่งซื้อ เลขที่|" & f141_data.GET_REF_DOC_NO & _
                  "|ลงวันที่|" & ThaiLongDate(f141_data.GET_REF_DOC_DATE) & VSP_NEW_LINE
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
         printData = "อ้างถึง|สัญญาจ้าง/ใบสั่งจ้าง เลขที่|" & f141_data.GET_REF_DOC_NO & _
                  "|ลงวันที่|" & ThaiLongDate(f141_data.GET_REF_DOC_DATE) & VSP_NEW_LINE
      End If
      Call .AddTable(DETAIL_FORMAT_H2, "", printData, mCol)
      
      
      Call DrawLineDotColumn(DETAIL_FORMAT_H2, 3, 5)
      
      printFormat = IIf(blnSupplierS, DETAIL_FORMAT_M1_S, DETAIL_FORMAT_M1_C)
      
      exName = ""
      blnAdjustFont = False
      
      Call CalText(mVSP, printFormat, f141_data.GET_SUPPLIER_NAME, _
                   IIf(blnSupplierS, 3, 5), calData)
      
      If UBound(calData) > 0 Then
         For i = 1 To UBound(calData)
            exName = exName & calData(i)
         Next
         
         exFormat = IIf(blnSupplierS, DETAIL_FORMAT_M2_S, DETAIL_FORMAT_M2_C)
         Call CalText(mVSP, exFormat, exName, 1, exCalData)
         
         If UBound(exCalData) > 0 Then
            blnAdjustFont = True
         End If
      End If
      
      printData = "|ตามสัญญาซื้อขาย/ใบสั่งซื้อที่อ้างถึง ท่าน/ห้าง|" & _
                  IIf(blnSupplierS, calData(0), "") & _
                  IIf(blnSupplierC, "|/บริษัท|" & calData(0), "") & _
                  VSP_NEW_LINE
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
         printData = "|ตามสัญญาจ้าง/ใบสั่งจ้างที่อ้างถึง ท่าน/ห้าง|" & _
                     IIf(blnSupplierS, calData(0), "") & _
                     IIf(blnSupplierC, "|/บริษัท|" & calData(0), "") & _
                     VSP_NEW_LINE
      End If
      If blnAdjustFont Then
         Call .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(FONT_SIZE_EX, tcFontSize, 1, IIf(blnSupplierS, 3, 5))
         Call .EndTable
      Else
         Call .AddTable(printFormat, "", printData, mCol)
      End If
      
      Call DrawLineDotColumn(printFormat, 3, IIf(blnSupplierC, 5, 0))
      
      printFormat = IIf(blnSupplierS, DETAIL_FORMAT_M2_S, DETAIL_FORMAT_M2_C)
      
      printData = exName & IIf(blnSupplierS, "|/บริษัท|", "") & _
                  "|ซึ่งเป็นผู้ขายตกลงจะส่งมอบสิ่งของตามสัญญาครบถ้วนถูกต้อง" & VSP_NEW_LINE
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
         printData = exName & IIf(blnSupplierS, "|/บริษัท|", "") & _
                     "|ซึ่งเป็นผู้รับจ้างตกลงจะส่งมอบงานตามสัญญาครบถ้วนถูกต้อง" & VSP_NEW_LINE
      End If
                  
      If blnAdjustFont Then
         Call .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(FONT_SIZE_EX, tcFontSize, 1, 1)
         Call .EndTable
      Else
         Call .AddTable(printFormat, "", printData, mCol)
      End If
      
      Call DrawLineDotColumn(printFormat, 1, IIf(blnSupplierS, 3, 0))
      
      exName = ""
      blnAdjustFont = False
      
      printFormat = IIf(blnSupplierS, DETAIL_FORMAT_M3_S, DETAIL_FORMAT_M3_C)
      
      Call CalText(mVSP, printFormat, f141_data.GET_SUPPLIER_NAME, _
                   IIf(blnSupplierS, 8, 10), calData)
      
      If UBound(calData) > 0 Then
         For i = 1 To UBound(calData)
            exName = exName & calData(i)
         Next
         
         exFormat = IIf(blnSupplierS, DETAIL_FORMAT_M4_S, DETAIL_FORMAT_M4_C)
         Call CalText(mVSP, exFormat, exName, 1, exCalData)
         
         If UBound(exCalData) > 0 Then
            blnAdjustFont = True
         End If
      End If
      
      printData = "ภายในวันที่|" & _
                  f141_data.GET_EXPIRE_DAY & "|เดือน|" & _
                  f141_data.GET_EXPIRE_MONTH & "|พ.ศ.|" & _
                  f141_data.GET_EXPIRE_YEAR & "|แต่ท่าน/ห้าง|" & _
                  IIf(blnSupplierC, "|/บริษัท|", "") & calData(0) & VSP_NEW_LINE
      
      If blnAdjustFont Then
         Call .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(FONT_SIZE_EX, tcFontSize, 1, IIf(blnSupplierS, 8, 10))
         Call .EndTable
      Else
         Call .AddTable(printFormat, "", printData, mCol)
      End If
      
      Call DrawLineDotColumn(printFormat, 2, 4, 6)
      Call DrawLineDotColumn(printFormat, 8, IIf(blnSupplierC, 10, 0))
      
      printFormat = IIf(blnSupplierS, DETAIL_FORMAT_M4_S, DETAIL_FORMAT_M4_C)
      
      printData = exName & IIf(blnSupplierS, "|/บริษัท|", "") & _
                  "|ได้ส่งมอบครบถ้วนถูกต้อง|เมื่อวันที่|" & f141_data.GET_F141_FINE_START_DAY & _
                  "|เดือน|" & f141_data.GET_F141_FINE_START_MONTH & VSP_NEW_LINE
                  
      If blnAdjustFont Then
         Call .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(FONT_SIZE_EX, tcFontSize, 1, 1)
         Call .EndTable
      Else
         Call .AddTable(printFormat, "", printData, mCol)
      End If
      
      Call DrawLineDotColumn(printFormat, 1, 6)
      
      If blnSupplierS Then
         Call DrawLineDotColumn(printFormat, 3, 8)
      ElseIf blnSupplierC Then
         Call DrawLineDotColumn(printFormat, 4)
      End If
      
      printData = "พ.ศ.|" & f141_data.GET_F141_FINE_START_YEAR & "|ซึ่งได้ล่วงเลยกำหนดเวลาส่งมอบไปแล้วอันเป็นการผิดสัญญา ซึ่งกรมทางหลวงก็ได้มีหนังสือแจ้ง"
      Call .AddTable(DETAIL_FORMAT_M5, "", printData, mCol)
      
      Call DrawLineDotColumn(DETAIL_FORMAT_M5, 2)
      
      exName = ""
      blnAdjustFont = False

      printFormat = IIf(blnSupplierS, DETAIL_FORMAT_M6_S, DETAIL_FORMAT_M6_C)

      Call CalText(mVSP, printFormat, f141_data.GET_SUPPLIER_NAME, IIf(blnSupplierS, 2, 4), calData)

      If UBound(calData) > 0 Then
         For i = 1 To UBound(calData)
            exName = exName & calData(i)
         Next

         exFormat = IIf(blnSupplierS, DETAIL_FORMAT_M7_S, DETAIL_FORMAT_M7_C)
         Call CalText(mVSP, exFormat, exName, 1, exCalData)

         If UBound(exCalData) > 0 Then
            blnAdjustFont = True
         End If
      End If

      printData = "การปรับให้ท่าน/ห้าง|" & IIf(blnSupplierC, "|/บริษัท|", "") & _
                  calData(0) & VSP_NEW_LINE

      If blnAdjustFont Then
         Call .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(FONT_SIZE_EX, tcFontSize, 1, IIf(blnSupplierS, 2, 4))
         Call .EndTable
      Else
         Call .AddTable(printFormat, "", printData, mCol)
      End If

      Call DrawLineDotColumn(printFormat, 2, IIf(blnSupplierC, 4, 0))

      printFormat = IIf(blnSupplierS, DETAIL_FORMAT_M7_S, DETAIL_FORMAT_M7_C)

      printData = exName & IIf(blnSupplierS, "|/บริษัท|", "") & _
                  "|ทราบแล้วนั้น" & VSP_NEW_LINE

      If blnAdjustFont Then
         Call .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(FONT_SIZE_EX, tcFontSize, 1, 1)
         Call .EndTable
      Else
         Call .AddTable(printFormat, "", printData, mCol)
      End If

      Call DrawLineDotColumn(printFormat, 1, IIf(blnSupplierS, 3, 0))

      exName = ""
      blnAdjustFont = False

      printFormat = IIf(blnSupplierS, DETAIL_FORMAT_S1_S, DETAIL_FORMAT_S1_C)

      Call CalText(mVSP, printFormat, f141_data.GET_SUPPLIER_NAME, IIf(blnSupplierS, 3, 5), calData)

      If UBound(calData) > 0 Then
         For i = 1 To UBound(calData)
            exName = exName & calData(i)
         Next

         exFormat = IIf(blnSupplierS, DETAIL_FORMAT_S2_S, DETAIL_FORMAT_S2_C)
         Call CalText(mVSP, exFormat, exName, 1, exCalData)

         If UBound(exCalData) > 0 Then
            blnAdjustFont = True
         End If
      End If

      printData = "|ฉะนั้น กรมทางหลวง จึงขอสงวนสิทธิ์ในการเรียกค่าปรับจาก ท่าน/ห้าง|" & _
                  IIf(blnSupplierS, calData(0), "") & _
                  IIf(blnSupplierC, "|/บริษัท|" & calData(0), "") & VSP_NEW_LINE

      If blnAdjustFont Then
         Call .StartTable
            Call .AddTable(printFormat, "", printData, mCol, , , , , False)
            Call .TableCell(FONT_SIZE_EX, tcFontSize, 1, IIf(blnSupplierS, 3, 5))
         Call .EndTable
      Else
         Call .AddTable(printFormat, "", printData, mCol)
      End If

      Call DrawLineDotColumn(printFormat, 3, IIf(blnSupplierC, 5, 0))

      printFormat = IIf(blnSupplierS, DETAIL_FORMAT_S2_S, DETAIL_FORMAT_S2_C)

      printData = exName & IIf(blnSupplierS, "|/บริษัท|", "") & _
                  "|เป็นรายวันๆละ|" & IIf(f141_data.GET_F141_FINE_PERDAY <> "", Format_Number(f141_data.GET_F141_FINE_PERDAY), "") & _
                  "|บาท|ตั้งแต่" & VSP_NEW_LINE

      If blnAdjustFont Then
         Call .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(FONT_SIZE_EX, tcFontSize, 1, 1)
         Call .EndTable
      Else
         Call .AddTable(printFormat, "", printData, mCol)
      End If

      Call DrawLineDotColumn(printFormat, 1, 3, IIf(blnSupplierS, 5, 0))

      exName = ""
      blnAdjustFont = False
      
      printFormat = DETAIL_FORMAT_S3 & VSP_NEW_LINE
      
      printData = "วันที่|" & f141_data.GET_F141_FINE_START_DAY & _
                  "|เดือน|" & f141_data.GET_F141_FINE_START_MONTH & _
                  "|พ.ศ.|" & f141_data.GET_F141_FINE_START_YEAR & _
                  "|จนถึงวันที่|" & f141_data.GET_F141_FINE_END_DAY & _
                  "|เดือน|" & f141_data.GET_F141_FINE_END_MONTH & _
                  "|พ.ศ.|" & f141_data.GET_F141_FINE_END_YEAR & VSP_NEW_LINE
      
      Call .AddTable(printFormat, "", printData, mCol)
      Call DrawLineDotColumn(printFormat, 2, 4, 6)
      Call DrawLineDotColumn(printFormat, 8, 10, 12)
      
      printFormat = DETAIL_FORMAT_S4 & VSP_NEW_LINE
      
      printData = "รวม|" & f141_data.GET_F141_FINE_DAY & "|วัน|เป็นเงิน|" & _
                  Format_Number(f141_data.GET_F141_TOTAL_FINE_AMOUNT, , , True) & _
                  "|บาท|" & VSP_NEW_LINE
      
      Call .AddTable(printFormat, "", printData, mCol)
      Call DrawLineDotColumn(printFormat, 2, 5)

      printFormat = DETAIL_FORMAT_L1 & VSP_NEW_LINE
      
      printData = "|จึงเรียนมาเพื่อทราบ" & VSP_NEW_LINE
      
      Call .AddTable(printFormat, "", printData, mCol)
      
      .FreeLine
      
      printData = "|ขอแสดงความนับถือ" & VSP_NEW_LINE
      Call .AddTable(DETAIL_FORMAT_L2, "", printData, mCol)

      .FreeLine
      
      printData = f141_data.GET_F141_AUTH_SECTION & "|" & VSP_NEW_LINE
      Call .AddTable_MAdj(DETAIL_FORMAT_L2, printData, mCol, "0.9|")
      
      If f141_data.GET_F141_AUTH_SECTION = "" Then Call DrawLineDotColumn(DETAIL_FORMAT_L2, 1)
      
      printData = "โทร|" & f141_data.GET_F141_AUTH_TEL & "|" & VSP_NEW_LINE
      Call .AddTable_MAdj(DETAIL_FORMAT_L3, printData, mCol, "|0.9|")
      
      If f141_data.GET_F141_AUTH_TEL = "" Then Call DrawLineDotColumn(DETAIL_FORMAT_L3, 2)
      
      printData = "|ได้รับหนังสือแจ้งสงวนสิทธิ์การเรียกค่าปรับแล้ว" & VSP_NEW_LINE
      Call .AddTable(DETAIL_FORMAT_L1, "", printData, mCol)
      
      printFormat = DETAIL_FORMAT_L4 & VSP_NEW_LINE
      
      printData = "|ลงชื่อ||ผู้ขาย/ตัวแทนผู้ขาย" & VSP_NEW_LINE
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
         printData = "|ลงชื่อ||ผู้รับจ้าง/ตัวแทนผู้รับจ้าง" & VSP_NEW_LINE
      End If
      Call .AddTable(printFormat, "", printData, mCol)
      Call DrawLineDotColumn(printFormat, 3)
      
      printFormat = DETAIL_FORMAT_L5 & VSP_NEW_LINE
      
      printData = "(||)" & VSP_NEW_LINE
      Call .AddTable(printFormat, "", printData, mCol)
      Call DrawLineDotColumn(printFormat, 2)
      
      printFormat = DETAIL_FORMAT_L4 & VSP_NEW_LINE
      
      printData = "|ลงชื่อ||ตัวแทนผู้ซื้อ" & VSP_NEW_LINE
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
            printData = "|ลงชื่อ||ตัวแทนผู้ว่าจ้าง" & VSP_NEW_LINE
      End If
      Call .AddTable(printFormat, "", printData, mCol)
      Call DrawLineDotColumn(printFormat, 3)
      
      printFormat = DETAIL_FORMAT_L5 & VSP_NEW_LINE
      
      printData = "(||)" & VSP_NEW_LINE
      Call .AddTable(printFormat, "", printData, mCol)
      Call DrawLineDotColumn(printFormat, 2)
      
      printFormat = DETAIL_FORMAT_L6 & VSP_NEW_LINE
      
      printData = "|วันที่|" & f141_data.GET_F141_DAY & "|เดือน|" & _
                  f141_data.GET_F141_MONTH & "|พ.ศ.|" & _
                  f141_data.GET_F141_YEAR & "|" & VSP_NEW_LINE
      Call .AddTable(printFormat, "", printData, mCol)
      
      Call DrawLineDotColumn(printFormat, 3, 5, 7)
      
   End With

   Call RollBackProperty

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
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

Private Sub DrawLineDotColumn(ByVal format As String, ByVal column1 As Long, Optional ByVal column2 As Long = 0, Optional ByVal column3 As Long = 0)
On Error GoTo ErrHandle
   
   Dim beforeCurrentY As Double
   
   With mVSP
      
      beforeCurrentY = .currentY
      .currentY = .currentY - ADJUST_UNDERLINE
      .penStyle = psDot
      
      If column1 > 0 Then
         Call DrawLineHorizonSpecial(mVSP, mCol, format, column1, column1)
      End If
      
      If column2 > 0 Then
         Call DrawLineHorizonSpecial(mVSP, mCol, format, column2, column2)
      End If
      
      If column3 > 0 Then
         Call DrawLineHorizonSpecial(mVSP, mCol, format, column3, column3)
      End If
      
      .penStyle = psSolid
      .currentY = beforeCurrentY
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawLineDotColumn")
   Err.Raise gErrhandler.LastErrNo, "DrawLineDotColumn", gErrhandler.LastErrMsg
End Sub

Private Function StrDup(pAmount As Long, dup As String) As String
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim s As String
   
   For i = 1 To pAmount
      s = s & dup
   Next
   
   StrDup = s
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "StrDup")
   Err.Raise gErrhandler.LastErrNo, "StrDup", gErrhandler.LastErrMsg
End Function
