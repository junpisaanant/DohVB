VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRepEMSFB06"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRptEMSFB06"
Private Const SCREEN_ID = "EMSSB14"
Private Const TITLE_NAME_P = "แบบแจ้งการปรับตามสัญญาซื้อขาย/ใบสั่งซื้อ"
Private Const TITLE_NAME_S = "แบบแจ้งการปรับตามสัญญาจ้าง/ใบสั่งจ้าง"

Private Const SUPPLIER_TYPE_S As String = "S"
Private Const SUPPLIER_TYPE_C As String = "C"

Private Const REPORT_HEADER_FORMAT_L1 As String = "^85|<15" & VSP_NEW_LINE
Private Const REPORT_HEADER_FORMAT_L2 As String = "^85|<5|<10" & VSP_NEW_LINE
Private Const REPORT_HEADER_FORMAT_L3 As String = "^10|^80|^10" & VSP_NEW_LINE
Private Const REPORT_HEADER_FORMAT_L4 As String = "<3|<25|<32|<40" & VSP_NEW_LINE
Private Const REPORT_HEADER_FORMAT_L5 As String = "^50|^5|^8|^6|^18|^5|^8" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_H1 = "<8|<92" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_H2 = "<8|<22|^41|^7|^22" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_M1_S = "<12|<33|^55" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M2_S = "<62|^7|^5|>26" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M4_S = "<12|<50|^38" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M5_S = "^53|^7|^5|>35" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_M3 = "<28|^4|^5|^14|^5|^7|<37" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_M1_C = "<12|<33|^5|^7|^43" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M2_C = "^74|>26" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M4_C = "<12|<50|^5|^7|^26" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_M5_C = "^65|>35" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_S1_S = "<12|<36|^52" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_S2_S = "^23|^7|^5|<20|^32|>13" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_S3_S = "^50|^7|^5|^15|^18|>5" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_S1_C = "<12|<36|^5|^7|^40" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_S2_C = "^35|<20|^32|>13" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_S3_C = "<7|^55|^15|^18|>5" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_S4 = "<31|<69" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_S4_EX = "<70|<30" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_S5 = "<12|<20|<68" & VSP_NEW_LINE

Private Const DETAIL_FORMAT_L1 = "<25|<35|^20|<20" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_L2 = "<70|<30" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_L3 = "<5|<65|<30" & VSP_NEW_LINE

Private Const FIX_LOGO_LEFT As Integer = 5175
Private Const FONT_SIZE_EX As Integer = 8
Private Const ADJUST_DETAIL_SIZE As Integer = 2
Private Const ADJUST_UNDERLINE As Integer = 100
Private Const ADJUST_FROM_LOGO_TOP As Integer = 180
Private Const ADJUST_FROM_LOGO_BOTTOM As Integer = 960

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1

Private f140_service As clsF140_141_DAO
Private f140_data As clsF140_141_DTO

Private mF140_ID As String
Private mCol() As Long

Private backUpFontName As String
Private backUpFontSize As Integer
Private backUpFontBold As Boolean
Private backUpTableBoarder As TableBorderSettings

Public Property Let SET_F140_ID(value As String)
   mF140_ID = value
End Property

Public Property Let SET_VSP(ByVal value As SVSP)
   Set mVSP = value
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set f140_service = New clsF140_141_DAO
   Set f140_data = New clsF140_141_DTO
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Set f140_service = Nothing
   Set f140_data = Nothing
   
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
   If Not RepEMSFB06(retCode) Then GoTo BEFORE_EXIT
   If Not Operate() Then GoTo BEFORE_EXIT
   
   Previews = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function RepEMSFB06(retCode As Long) As Boolean
On Error GoTo ErrHandle
   
   RepEMSFB06 = False
   
   f140_data.SET_F140_ID = mF140_ID
   
   If Not f140_service.RepEMSFB06(f140_data) Then GoTo BEFORE_EXIT
   
   RepEMSFB06 = True

BEFORE_EXIT:
   retCode = f140_data.GET_RET_CODE
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB06")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB06", gErrhandler.LastErrMsg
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
      
      printData = "|พ. 1-40" & VSP_NEW_LINE
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
         printData = "|พ. 1-42" & VSP_NEW_LINE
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
      
      printData = "ที่  |" & f140_data.GET_F140_NO & "||" & VSP_NEW_LINE
      
      Call .StartTable
      Call .AddTable(REPORT_HEADER_FORMAT_L4, "", printData, mCol)
      Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2)
      Call .EndTable
      
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      
      .currentY = beforeCurrentY
      
      printData = "|||" & gUser.org_name & "  " & gUser.Org_SHORT_ADDR & VSP_NEW_LINE
      Call .AddTable(REPORT_HEADER_FORMAT_L4, "", printData, mCol)
      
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
      
      printData = "|วันที่|" & Format_Number(f140_data.GET_F140_DAY, 0, , True) & _
                  "|เดือน |" & f140_data.GET_F140_MONTH & _
                  "|พ.ศ. |" & f140_data.GET_F140_YEAR & VSP_NEW_LINE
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
   
   Dim tmpData As String
   Dim exName As String
   Dim exFormat As String
   Dim exCalData() As String
   
   Dim i As Integer
   Dim beforeCurrentY As Double
   
   Dim blnAdjustEx As Boolean
   Dim blnAdjustFont As Boolean
   Dim blnSupplierS As Boolean
   Dim blnSupplierC As Boolean
     
   Select Case f140_data.GET_SUPPLIER_TYPE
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
      
      printData = "เรื่อง|" & f140_data.GET_F140_SUBJECT & VSP_NEW_LINE
      Call .AddTable_MAdj(DETAIL_FORMAT_H1, printData, mCol, "|0.9")
      
      printData = "เรียน|" & f140_data.GET_F140_INFORM & VSP_NEW_LINE
      Call .AddTable_MAdj(DETAIL_FORMAT_H1, printData, mCol, "|0.9")
      
      printData = "อ้างถึง|สัญญาซื้อขาย/ใบสั่งซื้อ เลขที่|" & f140_data.GET_REF_DOC_NO & "|ลงวันที่|" & ThaiLongDate(f140_data.GET_REF_DOC_DATE) & VSP_NEW_LINE
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
         printData = "อ้างถึง|สัญญาจ้าง/ใบสั่งจ้าง เลขที่|" & f140_data.GET_REF_DOC_NO & "|ลงวันที่|" & ThaiLongDate(f140_data.GET_REF_DOC_DATE) & VSP_NEW_LINE
      End If
      Call .AddTable(DETAIL_FORMAT_H2, "", printData, mCol)
      
      Call DrawLineDotColumn(DETAIL_FORMAT_H2, 3, 5)
      
      printFormat = IIf(blnSupplierS, DETAIL_FORMAT_M1_S, DETAIL_FORMAT_M1_C)
      
      exName = ""
      blnAdjustFont = False
      
      Call CalText(mVSP, printFormat, f140_data.GET_SUPPLIER_NAME, _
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
                  "|ซึ่งเป็นผู้ขายตกลงจะส่งมอบสิ่งของที่" & VSP_NEW_LINE
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
          printData = exName & IIf(blnSupplierS, "|/บริษัท|", "") & _
                  "|ซึ่งเป็นผู้รับจ้างตกลงจะส่งมอบงาน" & VSP_NEW_LINE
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

      printData = "ซื้อขายให้ครบถ้วนถูกต้อง ภายในวันที่|" & _
                  f140_data.GET_EXPIRE_DAY & "|เดือน|" & _
                  f140_data.GET_EXPIRE_MONTH & "|พ.ศ.|" & _
                  f140_data.GET_EXPIRE_YEAR & "|นั้น" & VSP_NEW_LINE
                  
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
          printData = "ให้ครบถ้วนถูกต้อง ภายในวันที่|" & _
                     f140_data.GET_EXPIRE_DAY & "|เดือน|" & _
                     f140_data.GET_EXPIRE_MONTH & "|พ.ศ.|" & _
                     f140_data.GET_EXPIRE_YEAR & "|นั้น" & VSP_NEW_LINE
      End If
      Call .AddTable(DETAIL_FORMAT_M3, "", printData, mCol)

      Call DrawLineDotColumn(DETAIL_FORMAT_M3, 2, 4, 6)
      
      exName = ""
      blnAdjustFont = False
      
      printFormat = IIf(blnSupplierS, DETAIL_FORMAT_M4_S, DETAIL_FORMAT_M4_C)
      
      Call CalText(mVSP, printFormat, f140_data.GET_SUPPLIER_NAME, IIf(blnSupplierS, 3, 5), calData)
   
      If UBound(calData) > 0 Then
         For i = 1 To UBound(calData)
            exName = exName & calData(i)
         Next
         
         exFormat = IIf(blnSupplierS, DETAIL_FORMAT_M5_S, DETAIL_FORMAT_M5_C)
         Call CalText(mVSP, exFormat, exName, 1, exCalData)
         
         If UBound(exCalData) > 0 Then
            blnAdjustFont = True
         End If
      End If
      
      printData = "|บัดนี้ ได้ล่วงเลยกำหนดเวลาส่งมอบสิ่งของตามสัญญาแล้ว แต่ท่าน/ห้าง|" & _
                  IIf(blnSupplierS, calData(0), "") & _
                  IIf(blnSupplierC, "|/บริษัท|" & calData(0), "") & VSP_NEW_LINE
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
      printData = "|บัดนี้ ได้ล่วงเลยกำหนดเวลาส่งมอบงานตามสัญญาแล้ว แต่ท่าน/ห้าง|" & _
                  IIf(blnSupplierS, calData(0), "") & _
                  IIf(blnSupplierC, "|/บริษัท|" & calData(0), "") & VSP_NEW_LINE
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
      
      printFormat = IIf(blnSupplierS, DETAIL_FORMAT_M5_S, DETAIL_FORMAT_M5_C)
         
      printData = exName & IIf(blnSupplierS, "|/บริษัท|", "") & _
                  "|ยังไม่ส่งมอบสิ่งของให้ครบถ้วนถูกต้องตามสัญญา" & VSP_NEW_LINE
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
         printData = exName & IIf(blnSupplierS, "|/บริษัท|", "") & _
                     "|ยังไม่ส่งมอบงานให้ครบถ้วนถูกต้องตามสัญญา" & VSP_NEW_LINE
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
      
      printFormat = IIf(blnSupplierS, DETAIL_FORMAT_S1_S, DETAIL_FORMAT_S1_C)
      
      Call CalText(mVSP, printFormat, f140_data.GET_SUPPLIER_NAME, IIf(blnSupplierS, 3, 5), calData)
      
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
      
      printData = "|ฉะนั้น กรมทางหลวงจึงเรียกค่าปรับจาก ท่าน/ห้าง|" & _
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
                  "|ตามข้อกำหนดในสัญญาข้อ|" & f140_data.GET_F140_CONTRACT_NO & _
                  "|โดยให้ ท่าน/ห้าง" & VSP_NEW_LINE
      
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
      
      printFormat = IIf(blnSupplierS, DETAIL_FORMAT_S3_S, DETAIL_FORMAT_S3_C)
      
      Call CalText(mVSP, printFormat, f140_data.GET_SUPPLIER_NAME, IIf(blnSupplierS, 1, 2), calData)
      
      If UBound(calData) > 0 Then
         blnAdjustFont = True
      End If
            
      printData = IIf(blnSupplierS, f140_data.GET_SUPPLIER_NAME & "|", "") & "/บริษัท|" & _
                  IIf(blnSupplierC, f140_data.GET_SUPPLIER_NAME, "") & _
                  "|นำเงินค่าปรับวันละ|" & Format_Number(f140_data.GET_F140_FINE_PERDAY, , , True) & _
                  "|บาท" & VSP_NEW_LINE
            
      If blnAdjustFont Then
         Call .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(FONT_SIZE_EX, tcFontSize, 1, IIf(blnSupplierS, 1, 2))
         Call .EndTable
      Else
         Call .AddTable(printFormat, "", printData, mCol)
      End If
      
      If blnSupplierS Then
         Call DrawLineDotColumn(printFormat, 1, 3, 5)
      ElseIf blnSupplierC Then
         Call DrawLineDotColumn(printFormat, 2, 4)
      End If
      
      printFormat = "<100|" & VSP_NEW_LINE
      
      printData = "นับตั้งแต่วันถัดจากวันครบกำหนดตามสัญญาซื้อขาย/ใบสั่งซื้อ   จนถึงวันที่ท่านได้นำสิ่งของมามอบให้  จนครบถ้วนถูกต้องตามสัญญาแล้ว  หรือวัน|" & VSP_NEW_LINE
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
         printData = "นับตั้งแต่วันถัดจากวันครบกำหนดตามสัญญาจ้าง/ใบสั่งจ้าง   จนถึงวันที่ท่านได้นำงานมามอบให้  จนครบถ้วนถูกต้องตามสัญญาแล้ว  หรือวัน|" & VSP_NEW_LINE
      End If
      Call .AddTable(printFormat, "", printData, mCol)
      
      tmpData = f140_data.GET_F140_PAY_AT
      If f140_data.GET_F140_PAY_AT = "" Then tmpData = " "
   
      printData = "บอกเลิกสัญญาไปชำระ ณ  กองการบัญชีและการเงินกรมทางหลวง|" & VSP_NEW_LINE
      Call .AddTable(printFormat, "", printData, mCol)
      
      Call CalText(mVSP, "<37|<63" & VSP_NEW_LINE, tmpData, 2, calData)
      
      exName = ""
      blnAdjustFont = False
      
      If UBound(calData) > 0 Then
         blnAdjustFont = True
         For i = 1 To UBound(calData)
            exName = exName & calData(i)
         Next
      End If
      
      printFormat = DETAIL_FORMAT_S4
      printData = "หรือ (สน.ทล.ม แขวงฯ, ศูนย์ฯ, โครงการฯ)|" & calData(0) & VSP_NEW_LINE
      
      Call .AddTable(printFormat, "", printData, mCol)
      Call DrawLineDotColumn(printFormat, 2)
      
      If blnAdjustFont Then
         printFormat = DETAIL_FORMAT_S4_EX
         Call .AddTable(printFormat, "", exName & "|" & VSP_NEW_LINE, mCol)
         Call DrawLineDotColumn("<30|^70" & VSP_NEW_LINE, 1)
      End If
      
      printData = "|จึงเรียนมาเพื่อทราบ|" & VSP_NEW_LINE
      Call .AddTable(DETAIL_FORMAT_S5, "", printData, mCol)
      
      .FreeLine
      
      printData = "||ขอแสดงความนับถือ|" & VSP_NEW_LINE
      Call .AddTable(DETAIL_FORMAT_L1, "", printData, mCol)

      .FreeLine
      
      printData = f140_data.GET_F140_AUTH_SECTION & "|" & VSP_NEW_LINE
      Call .AddTable_MAdj(DETAIL_FORMAT_L2, printData, mCol, "0.9|")
      
      If f140_data.GET_F140_AUTH_SECTION = "" Then Call DrawLineDotColumn(DETAIL_FORMAT_L2, 1)
      
      printData = "โทร|" & f140_data.GET_F140_AUTH_TEL & "|" & VSP_NEW_LINE
      Call .AddTable_MAdj(DETAIL_FORMAT_L3, printData, mCol, "|0.9|")
      
      If f140_data.GET_F140_AUTH_TEL = "" Then Call DrawLineDotColumn(DETAIL_FORMAT_L3, 2)
      
      .FreeLine
      
      printFormat = "<10|<90" & VSP_NEW_LINE
      
      printData = "หมายเหตุ|ถ้ามีการรับมอบสิ่งของต้องบอกสงวนสิทธิ์อีกครั้งตามมาตรา 381 วรรคท้ายด้วย" & VSP_NEW_LINE
      If gCurrAppPartType = gAppType.App_Part_Type_S Then
         printData = "หมายเหตุ|ถ้ามีการรับมอบงานต้องบอกสงวนสิทธิ์อีกครั้งตามมาตรา 381 วรรคท้ายด้วย" & VSP_NEW_LINE
      End If
      Call .StartTable
      Call .AddTable(printFormat, "", printData, mCol)
      Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 1)
      Call .EndTable
   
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
