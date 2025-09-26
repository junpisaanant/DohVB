VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRepEMSFB11"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRptEMSFB11"
Private Const SCREEN_ID = "EMSSB29"
Private Const TITLE_NAME = "ใบเบิกซ่อมของ"

Private Const HEADER_FORMAT = "^20|^60|^20" & VSP_NEW_LINE
Private Const COLUMN_FORMAT = "^!0|^84|^84|^264|^!349" & VSP_NEW_LINE
Private Const DETAIL_FORMAT = "^!0|^84|^84|<264|<!349" & VSP_NEW_LINE

Private Const DRAW_LINE_ADJ As Double = -90

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1

Private f409_service As clsF409_DAO
Private f409_data As clsF409_DTO

Private mCArray As CgrdArray
Private mCol() As Long

Private mF409_ID As String

Private mVatType As String
Private mVatRate As String

Private mTotalVat As Double
Private mTotalPrice As Double

Public Property Let SET_F409_ID(value As String)
   mF409_ID = value
End Property

Public Property Let SET_VSP(value As SVSP)
   Set mVSP = value
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set f409_service = New clsF409_DAO
   Set f409_data = New clsF409_DTO
   
   Set mCArray = New CgrdArray
   
   mCArray.init (GCOL_F409_D.C_COUNT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Set f409_service = Nothing
   Set f409_data = Nothing
   
   Set mCArray = Nothing
   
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
   
   Dim strprint As String
   Dim strformat As String
   
   Dim blnFontBold As Boolean
   Dim intFontSize As Integer
   Dim tbsTableBorder As TableBorderSettings
   
   With mVSP
      
      blnFontBold = .FontBold
      intFontSize = .FontSize
      tbsTableBorder = .TableBorder
      
      If mVSP.CurrentPage <> 1 Then
         If mVSP.SaveFile Then
            If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
         End If
      End If
      
      Call PrintDocumentPrefix
      Call PrintReportHeader
      Call PrintTableHeader
      
      mVSP.CancelPrintFile = False
      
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
   
   If Not Operate Then GoTo BEFORE_EXIT

   Preview = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview")
   Err.Raise gErrhandler.LastErrNo, "Preview", gErrhandler.LastErrMsg
End Function

Private Function RepEMSFB11() As Boolean
On Error GoTo ErrHandle

   RepEMSFB11 = False
   
   f409_data.SET_F409_ID = mF409_ID
   
   If Not f409_service.GetF409(f409_data) Then GoTo BEFORE_EXIT
   
   RepEMSFB11 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB11")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB11", gErrhandler.LastErrMsg
End Function

Private Function Operate() As Boolean
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String

   Operate = False
   
   If Not RepEMSFB11() Then GoTo BEFORE_EXIT
   
   With mVSP
      
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = orPortrait
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      .StartDoc (True)
      
         Call PrintTableDetail
         Call PrintSignature
      
      .EndDoc
   
   End With
   
   Call PrintOverlayPageNo(mVSP, , mVSP.MarginTop + 300, taRightMiddle)

   Operate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintDocumentPrefix()
On Error GoTo ErrHandle
   
   Dim strprint As String
   Dim strformat As String
   Dim tmpCurrentY As Double
   
   With mVSP
      
      .TableBorder = tbNone
      tmpCurrentY = .currentY
      .currentY = .MarginTop - 300 ' Adjustable Position
      
      strformat = ">100|" & VSP_NEW_LINE
      
      strprint = "แบบ พ.4-09|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol())
      
      strprint = "กรมทางหลวง|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol())
      
      .currentY = tmpCurrentY
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDocumentPrefix")
   Err.Raise gErrhandler.LastErrNo, "PrintDocumentPrefix", gErrhandler.LastErrMsg
End Sub

Private Sub PrintReportHeader()
On Error GoTo ErrHandle
   
   Dim strprint As String
   Dim strformat As String
   Dim TFontSize As Integer
   
   Dim TCurrentY As Double
   
   With mVSP
      
      .TableBorder = tbNone
      
      TFontSize = .FontSize
      .FontSize = 16
      .FontBold = True
      
      strformat = HEADER_FORMAT
      strprint = "|" & TITLE_NAME & "|" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol())
      
      .FontBold = False
      .FontSize = TFontSize
      
      .FreeLine
      
      'Line #1
      strformat = "<15|<53|>11|<21" & VSP_NEW_LINE
      strprint = "กองหรือเขตการทาง|" & f409_data.GET_DEPARTMENT & "|เลขที่|" & f409_data.GET_F409_NO & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol())
      
      If Len(f409_data.GET_DEPARTMENT) = 0 Then
         Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 2, 2, DRAW_LINE_ADJ)
      End If
      If Len(f409_data.GET_F409_NO) = 0 Then
         Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 4, 4, DRAW_LINE_ADJ)
      End If
      
      'Line #2
      strformat = "<17|<37|>26|<21" & VSP_NEW_LINE
      strprint = "แผนกหรือแขวงการทาง|" & f409_data.GET_SECTION & "|วันที่|" & ThaiShortDate(f409_data.GET_F409_DATE) & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol())
      
      If Len(f409_data.GET_SECTION) = 0 Then
         Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 2, 2, DRAW_LINE_ADJ)
      End If
      If Len(f409_data.GET_F409_DATE) = 0 Then
         Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 4, 4, DRAW_LINE_ADJ)
      End If
      
      'Line #3
      strformat = "<7|<93" & VSP_NEW_LINE
      strprint = "เรียน|" & f409_data.GET_INFORM & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol())
      
      If Len(f409_data.GET_INFORM) = 0 Then
         Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 2, 2, DRAW_LINE_ADJ)
      End If
      
      'Line #4
      Dim strTypeDate As String
      If f409_data.GET_EXPECT_DATE_TYPE = gExpectDate.Working Then
         strTypeDate = "วันทำการ"
         strformat = "<52|<13|>21|^6|<8" & VSP_NEW_LINE
      Else
         strTypeDate = "วัน"
         strformat = "<53|<15|>21|^7|<4" & VSP_NEW_LINE
      End If
      strprint = "ขอให้จัดการซ่อมสิ่งของต่าง ๆ ตามรายการแจ้งข้างล่างนี้||ต้องการให้แล้วเสร็จภายใน|" & f409_data.GET_EXPECT_DATE & "|" & strTypeDate & VSP_NEW_LINE
      Call .AddTable(strformat, "", strprint, mCol())
      
      If Len(f409_data.GET_EXPECT_DATE) = 0 Then
         Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 4, 4, DRAW_LINE_ADJ)
      End If
      
      'Line #5
      If Len(f409_data.GET_CONSIGN_LOC) > 0 Then
         strformat = "<100|" & VSP_NEW_LINE
         strprint = "เมื่อซ่อมแล้วส่งไปยัง" & Space(10) & f409_data.GET_CONSIGN_LOC & "|" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol())
      Else
         strformat = "<15|<85" & VSP_NEW_LINE
         strprint = "เมื่อซ่อมแล้วส่งไปยัง|" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol())
         Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 2, 2, DRAW_LINE_ADJ)
      End If
      
      'Line #6
      If Len(f409_data.GET_REPAIR_COST_DESC) > 0 Then
         strformat = "<100|" & VSP_NEW_LINE
         strprint = "คิดเงินค่าซ่อมและขนส่งในลักษณะบัญชี" & Space(10) & f409_data.GET_REPAIR_COST_DESC & "|" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol())
      Else
         strformat = "<28|<72" & VSP_NEW_LINE
         strprint = "คิดเงินค่าซ่อมและขนส่งในลักษณะบัญชี|" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol())
         Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 2, 2, DRAW_LINE_ADJ)
      End If
         
      .FreeLine
      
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
   
   With mVSP
      
      .TableBorder = tbAll
      
      strformat = "^84|^84|^264|^349" & VSP_NEW_LINE
      strprint = "ลำดับ|จำนวน|ชื่อสิ่งของ|รายการชำรุดที่ต้องการให้ซ่อม" & VSP_NEW_LINE
      
      Call .AddTable(strformat, "", strprint, mCol)
      
      .TableBorder = tbNone
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTableHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintTableHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTableDetail()
On Error GoTo ErrHandle
   
   Dim i As Long, j As Long
   Dim strformat As String
   Dim stradjfmt As String
   Dim strprint As String
   
   Dim pdata() As String
   
   Dim dblSignHeight As Double
   Dim dblTextHeight_Detail As Double
   Dim dblTextHeight_Service As Double
   
   Dim dblStart_Y As Double
   Dim dblCurrent_Y_Start As Double
   Dim dblCurrent_Y_End As Double
   
   Dim strASSET_NAME_DETAIL As String
   
   Dim mCServiceArray As CgrdArray
   
   strformat = DETAIL_FORMAT
   stradjfmt = "0|0|0|0.9|0.9"
   
   With mVSP
      
      .TableBorder = tbColumns

      Set mCArray = f409_data.GET_F409_ARRAY_D
      
      dblTextHeight_Detail = 0
      dblTextHeight_Service = 0
      
      For i = 1 To mCArray.ItemCount
         If Not (dblTextHeight_Detail = 0 Or dblTextHeight_Service = 0) Then
            .currentY = IIf(dblTextHeight_Detail > dblTextHeight_Service, dblTextHeight_Detail, dblTextHeight_Service)
         End If
         
         dblStart_Y = .currentY
         
         If Not f409_data.GetRowDataDetail(pdata(), i) Then GoTo BEFORE_EXIT
         
         strASSET_NAME_DETAIL = pdata(GCOL_F409_D.C_REPAIR_DESC_D) _
                              & "หมายเลข " & pdata(GCOL_F409_D.C_OFF_EQ_NO) & vbCrLf _
                              & pdata(GCOL_F409_D.C_REMARK_D)
         
         strprint = "|" & _
                    i & "|" & pdata(GCOL_F409_D.C_QUANTITY) _
                      & "|" & strASSET_NAME_DETAIL _
                      & "|" _
                      & VSP_NEW_LINE
                      
         Call .AddTable_MAdj(strformat, strprint, mCol, stradjfmt)
         dblTextHeight_Detail = .currentY
         
         .currentY = dblStart_Y
         
         If Not f409_data.GetDataDetailD2(mCServiceArray, i - 1) Then GoTo BEFORE_EXIT
         For j = 1 To mCServiceArray.ItemCount
            strprint = "||||" _
                      & j & ". " & mCServiceArray(j, GCOL_F409_D2.C_REPAIR_DESC_R) & "|" _
                      & VSP_NEW_LINE
            
            Call .AddTable_MAdj(strformat, strprint, mCol, stradjfmt)
         Next j
         dblTextHeight_Service = .currentY
      Next
      
      Call PrintSignature(True, dblSignHeight)
      
      Do
         strprint = "|||||" & VSP_NEW_LINE
         Call .AddTable_MAdj(strformat, strprint, mCol, stradjfmt)
      Loop Until .currentY >= (.PageHeight - .MarginBottom - dblSignHeight)
      
      Call DrawLineHorizonSpecial(mVSP, mCol(), strformat, 1, 5)
      
      .TableBorder = tbNone
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTableDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintTableDetail", gErrhandler.LastErrMsg
End Sub

Private Sub DrawLineHorizonSpacial_2(ByVal mVSP As SVSP, pcol() As Long, ByVal penStyle As PenStyleSettings, ByVal strformat As String, ByVal iColStart As Long, ByVal iColEnd As Long, ByVal adjY As Double)
On Error GoTo ErrHandle

Dim TCurrentY As Double
Dim TPenStyle As PenStyleSettings

   With mVSP
      
      TCurrentY = .currentY
      TPenStyle = .penStyle
      .penStyle = penStyle
      .currentY = .currentY + adjY
      
      Call DrawLineHorizonSpecial(mVSP, pcol(), strformat, iColStart, iColEnd)
      
      .penStyle = TPenStyle
      .currentY = TCurrentY
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawLineHorizontalSpacial")
   Err.Raise gErrhandler.LastErrNo, "DrawLineHorizontalSpacial", gErrhandler.LastErrMsg
End Sub

Private Function Format_Sign(pSignName As String) As String
On Error GoTo ErrHandle

   If pSignName = "" Then
      Format_Sign = "(||)"
   Else
      Format_Sign = "|(" & pSignName & ")|"
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Sign")
   Err.Raise gErrhandler.LastErrNo, "Format_Sign", gErrhandler.LastErrMsg
End Function

Private Sub PrintSignature(Optional ByVal bMeasure As Boolean = False, Optional ByRef dCalcHeight As Double)
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   Dim iLine As Integer
   
   Dim OneLineHeight As Double
   Dim iFreeLineCount As Integer
   
   With mVSP
      
      If Not bMeasure Then
         .TableBorder = tbNone
         .FreeLine
      Else
         iFreeLineCount = iFreeLineCount + 1
      End If
      
      'Line 1
      strformat = "<30|<40|<7|<23" & VSP_NEW_LINE
      strprint = "ได้ส่งของดังกล่าวข้างบนนี้มาให้แล้วโดยทาง|" & f409_data.GET_CONSIGN_BY & "|เมื่อวันที่|" & ThaiDate(f409_data.GET_CONSIGN_DATE) & VSP_NEW_LINE
      
      If bMeasure Then
         Call CalTable(mVSP, mCol(), strformat, strprint, dCalcHeight)
      Else
         Call .AddTable(strformat, "", strprint, mCol())
         
         If Len(f409_data.GET_CONSIGN_BY) = 0 Then
            Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 2, 2, -100)
         End If
         If Len(f409_data.GET_CONSIGN_DATE) = 0 Then
            Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 4, 4, -100)
         End If
      End If
      
      'Line 2
      strformat = "<15|<55|<7|<23" & VSP_NEW_LINE
      strprint = "ตามใบส่งของเลขที่|" & f409_data.GET_INVOICE_NO & "|ลงวันที่|" & ThaiDate(f409_data.GET_INVOICE_DATE) & VSP_NEW_LINE
      
      If bMeasure Then
         Call CalTable(mVSP, mCol(), strformat, strprint, dCalcHeight)
      Else
         Call .AddTable(strformat, "", strprint, mCol())
         If Len(f409_data.GET_INVOICE_NO) = 0 Then
            Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 2, 2, -100)
         End If
         If Len(f409_data.GET_INVOICE_DATE) = 0 Then
            Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 4, 4, -100)
         End If
      End If
      
      If Not bMeasure Then
         .FreeLine
      Else
         iFreeLineCount = iFreeLineCount + 1
      End If
      
      'Line 3
      strformat = "<4|^64|^26|^6" & VSP_NEW_LINE
      strprint = "||เห็นสมควรซ่อมได้|" & VSP_NEW_LINE
      
      If bMeasure Then
         Call CalTable(mVSP, mCol(), strformat, strprint, dCalcHeight)
      Else
         Call .AddTable(strformat, "", strprint, mCol())
      End If
      
      If Not bMeasure Then
         .currentY = .currentY + 200
      End If
      
      'Line Signature #1
      strformat = "<4|>11|^23|>30|^26|^6" & VSP_NEW_LINE
      strprint = "|ลงนามผู้ขอซ่อม||ลงนาม||" & VSP_NEW_LINE
      
      If bMeasure Then
         Call CalTable(mVSP, mCol(), strformat, strprint, dCalcHeight)
      Else
         Call .AddTable(strformat, "", strprint, mCol())
         
         Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 3, 3, -100)
         Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 5, 5, -100)
      End If
      
      'Line Signature #2
      strformat = "<4|>11|^23|<1|^27|>2|^26|<2|<5" & VSP_NEW_LINE
      strprint = "|" & Format_Sign(f409_data.GET_REQUEST_NAME) & "||" & Format_Sign(f409_data.GET_REASON_NAME) & "|" & VSP_NEW_LINE
      
      If bMeasure Then
         Call CalTable(mVSP, mCol(), strformat, strprint, dCalcHeight)
      Else
         Call .AddTable(strformat, "", strprint, mCol())
         If Len(f409_data.GET_REQUEST_NAME) = 0 Then
            Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 3, 3, -100)
         End If
         If Len(f409_data.GET_REASON_NAME) = 0 Then
            Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 7, 7, -100)
         End If
      End If
      
      'Line Signature #3
      strformat = "<4|>11|^23|>30|^26|^6" & VSP_NEW_LINE
      strprint = "|ตำแหน่ง|" & f409_data.GET_REQUEST_POSITION & "|ตำแหน่ง|" & f409_data.GET_REASON_POSITION & "|" & VSP_NEW_LINE
      
      If bMeasure Then
         Call CalTable(mVSP, mCol(), strformat, strprint, dCalcHeight)
      Else
         Call .AddTable(strformat, "", strprint, mCol())
         If Len(f409_data.GET_REQUEST_POSITION) = 0 Then
            Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 3, 3, -100)
         End If
         If Len(f409_data.GET_REASON_POSITION) = 0 Then
            Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 5, 5, -100)
         End If
      End If
      
      If Not bMeasure Then
         .FreeLine
      Else
         iFreeLineCount = iFreeLineCount + 1
      End If
      
      'Line Signature #4
      strformat = "^38|^28|^34" & VSP_NEW_LINE
      strprint = "|อนุญาติให้ซ่อมได้|" & VSP_NEW_LINE
      
      If bMeasure Then
         Call CalTable(mVSP, mCol(), strformat, strprint, dCalcHeight)
      Else
         Call .AddTable(strformat, "", strprint, mCol())
      End If
            
      'Line Signature #5
      If Not bMeasure Then
         .currentY = .currentY + 100
      End If
      
      strformat = ">38|^28|<34" & VSP_NEW_LINE
      strprint = "ลงนาม||" & VSP_NEW_LINE
      
      If bMeasure Then
         Call CalTable(mVSP, mCol(), strformat, strprint, dCalcHeight)
      Else
         Call .AddTable(strformat, "", strprint, mCol())
         
         Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 2, 2, -100)
      End If
            
      'Line Signature #6
      strformat = ">38|^28|<34" & VSP_NEW_LINE
      strprint = "" & Format_Sign(f409_data.GET_APPROVE_NAME) & "" & VSP_NEW_LINE
      
      If bMeasure Then
         Call CalTable(mVSP, mCol(), strformat, strprint, dCalcHeight)
      Else
         Call .AddTable(strformat, "", strprint, mCol())
         If Len(f409_data.GET_APPROVE_NAME) = 0 Then
            Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 2, 2, -100)
         End If
      End If
            
      'Line Signature #7
      strformat = ">38|^28|<34" & VSP_NEW_LINE
      strprint = "ตำแหน่ง|" & f409_data.GET_APPROVE_POSITION & "|" & VSP_NEW_LINE
      
      If bMeasure Then
         Call CalTable(mVSP, mCol(), strformat, strprint, dCalcHeight)
      Else
         Call .AddTable(strformat, "", strprint, mCol())
         If Len(f409_data.GET_APPROVE_POSITION) = 0 Then
            Call DrawLineHorizonSpacial_2(mVSP, mCol(), psDot, strformat, 2, 2, -100)
         End If
      End If
      
      If bMeasure Then
         Call CalTable(mVSP, mCol(), "<100|", "asdfasdf|", OneLineHeight)
      End If
      
      dCalcHeight = dCalcHeight + (OneLineHeight * iFreeLineCount) + 1000
            
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSignature")
   Err.Raise gErrhandler.LastErrNo, "PrintSignature", gErrhandler.LastErrMsg
End Sub
