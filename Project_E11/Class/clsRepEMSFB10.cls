VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRepEMSFB10"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRptEMSFB10"
Private Const SCREEN_ID = "EMSSB25"
Private Const TITLE_NAME = "ใบสั่งซื้อ/จ้าง"

Private Const HEADER_FORMAT = "^20|^60|^20" & VSP_NEW_LINE
Private Const COLUMN_FORMAT = "^8|^20|^30|^10|^10|^10|^12" & VSP_NEW_LINE
Private Const DETAIL_FORMAT = "^8|<20|<30|>10|<10|>10|>12" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_L2 = ">88|>12" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_L3 = "^8|<80|>12" & VSP_NEW_LINE
Private Const DETAIL_FORMAT_L4 = "^58|^42|^0" & VSP_NEW_LINE

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1

Private f128_service As clsF128_DAO
Private f128_data As clsF128_DTO

Private mCArray As CgrdArray
Private mCol() As Long

Private mF128_ID As String

Private mVatType As String
Private mVatRate As String

Private mTotalVat As Double
Private mTotalPrice As Double

Public Property Let SET_F128_ID(value As String)
   mF128_ID = value
End Property

Public Property Let SET_VSP(value As SVSP)
   Set mVSP = value
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set f128_service = New clsF128_DAO
   Set f128_data = New clsF128_DTO
   
   Set mCArray = New CgrdArray
   
   mCArray.init (REPEMSFB10_DETAIL.COL_COUNT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Set f128_service = Nothing
   Set f128_data = Nothing
   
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

Private Function RepEMSFB10() As Boolean
On Error GoTo ErrHandle

   RepEMSFB10 = False
   
   f128_data.SET_F128_ID = mF128_ID
   
   If Not f128_service.RepEMSFB10(f128_data) Then GoTo BEFORE_EXIT
   
   Set mCArray = f128_data.GET_F128_ARRAY_D
   
   RepEMSFB10 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB10")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB10", gErrhandler.LastErrMsg
End Function

Private Function Operate() As Boolean
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String

   Operate = False
   
   If Not RepEMSFB10() Then GoTo BEFORE_EXIT
   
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
         Call PrintDetailSummary
      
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
   
   Dim strprint As String
   Dim strformat As String
   
   With mVSP
      
      .TableBorder = tbNone
      
      strformat = HEADER_FORMAT
      strprint = "|" & TITLE_NAME & "|" & VSP_NEW_LINE
      
      .StartTable
      
         Call .AddTable(strformat, "", strprint, mCol)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 2)
         
      .EndTable
      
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
      
      strformat = COLUMN_FORMAT
      strprint = "ลำดับที่|รหัส GPSC / รหัสพัสดุเดิม|รายละเอียดพัสดุ|จำนวนที่สั่ง|หน่วย|ราคาต่อหน่วย|มูลค่ารวม" & VSP_NEW_LINE
      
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
   
   Dim i As Integer
   Dim strformat As String
   Dim strprint As String
   
   strformat = DETAIL_FORMAT
   
   With mVSP
      
      .TableBorder = tbAll
      
      For i = 1 To mCArray.ItemCount
         
         mVatType = mCArray(i, REPEMSFB10_DETAIL.COL_VAT_TYPE)
         mVatRate = mCArray(i, REPEMSFB10_DETAIL.COL_VAT_RATE)
         
         mTotalVat = mCArray(i, REPEMSFB10_DETAIL.COL_VAT_AMT)
         mTotalPrice = mCArray(i, REPEMSFB10_DETAIL.COL_TOT_PRICE)
         
         strprint = Format_Number(mCArray(i, REPEMSFB10_DETAIL.COL_ORDER_NO), 0, , True) & "|" _
                  & mCArray(i, REPEMSFB10_DETAIL.COL_GPSC_CODE) & "|" _
                  & mCArray(i, REPEMSFB10_DETAIL.COL_DETAIL) & "|" _
                  & Format_Number(mCArray(i, REPEMSFB10_DETAIL.COL_QUANTITY), 0, , True) & "|" _
                  & mCArray(i, REPEMSFB10_DETAIL.COL_UNIT_NAME) & "|" _
                  & Format_Number(mCArray(i, REPEMSFB10_DETAIL.COL_PRICE), , , True) & "|" _
                  & Format_Number(mCArray(i, REPEMSFB10_DETAIL.COL_TOT_PRICE_NOVAT), , , True) & VSP_NEW_LINE
         
         If i + 1 > mCArray.ItemCount Then
            If Not CheckReportHeight(strprint) Then
               .NewPage
            End If
         End If
         Call .AddTable_MAdj(strformat, strprint, mCol, "0|0.9|0.9|0|0|0|0")
      Next
      
      .TableBorder = tbNone
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTableDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintTableDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetailSummary()
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   Dim blnFontBold As Boolean
   Dim dblStartY As Double
   
   With mVSP
      
      .TableBorder = tbAll
      
      strformat = DETAIL_FORMAT_L2
      strprint = "ภาษีมูลค่าเพิ่ม  " & mVatRate & "  %|" & Format_Number(mTotalVat) & VSP_NEW_LINE
      
      Call .AddTable(strformat, "", strprint, mCol)
      
      blnFontBold = .FontBold
      .FontBold = True
      
      strformat = DETAIL_FORMAT_L3
      strprint = "รวมเงิน|" & ConvertBathtoString(CDbl(mTotalPrice)) & "|" & Format_Number(mTotalPrice, , , True) & VSP_NEW_LINE
      
      Call .AddTable(strformat, "", strprint, mCol)
      
      .FontBold = blnFontBold
      
      strformat = "<100|" & VSP_NEW_LINE
      strprint = "หมายเหตุ|" & VSP_NEW_LINE
      
      Call .AddTable(strformat, "", strprint, mCol)
      
      .TableBorder = tbNone
      
      dblStartY = .currentY
      
      strformat = DETAIL_FORMAT_L4
      strprint = "(ลงชื่อ)|(ลงชื่อ)||" & VSP_NEW_LINE
      
      Call .AddTable(strformat, "", strprint, mCol)
      
      strprint = "||" & VSP_NEW_LINE
      
      Call .AddTable(strformat, "", strprint, mCol)
      Call .AddTable(strformat, "", strprint, mCol)
      
      Call DrawLineVerticalSpecial(mVSP, mCol, strformat, 1, dblStartY, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strformat, 2, dblStartY, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strformat, 3, dblStartY, .currentY)
      Call DrawLineHorizonSpecial(mVSP, mCol, strformat, 1, 3)
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetailSummary")
   Err.Raise gErrhandler.LastErrNo, "PrintDetailSummary", gErrhandler.LastErrMsg
End Sub

Private Function CheckReportHeight(pPrint As String) As Boolean
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   Dim dblTextHeight As Double
   Dim blnFontBold As Boolean
   
   Dim dblStartY As Double
   Dim tbBD As Integer
   
   CheckReportHeight = False
   
   With mVSP
      
      dblTextHeight = 0
      tbBD = .TableBorder
      
      strformat = DETAIL_FORMAT
      strprint = pPrint
      
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strformat = DETAIL_FORMAT_L2
      strprint = "ภาษีมูลค่าเพิ่ม  " & f128_data.GET_VAT_RATE & "  %|" & Format_Number(f128_data.GET_VAT_AMOUNT) & VSP_NEW_LINE
      
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      blnFontBold = .FontBold
      .FontBold = True
      
      strformat = DETAIL_FORMAT_L3
      strprint = "รวมเงิน|" & ConvertBathtoString(CDbl(mTotalPrice)) & "|" & Format_Number(mTotalPrice, , , True) & VSP_NEW_LINE
      
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      .FontBold = blnFontBold
      
      strformat = "<100|" & VSP_NEW_LINE
      strprint = "หมายเหตุ|" & VSP_NEW_LINE
      
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      .TableBorder = tbNone
      
      dblStartY = .currentY
      
      strformat = DETAIL_FORMAT_L4
      strprint = "(ลงชื่อ)|(ลงชื่อ)||" & VSP_NEW_LINE
      
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      strprint = "||" & VSP_NEW_LINE
      
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      Call CalTable(mVSP, mCol, strformat, strprint, dblTextHeight)
      
      If Not CheckNotExceedPage(mVSP, dblTextHeight) Then
         GoTo BEFORE_EXIT
      End If
      
      .TableBorder = tbBD
      
   End With
   
   CheckReportHeight = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckReportHeight")
   Err.Raise gErrhandler.LastErrNo, "CheckReportHeight", gErrhandler.LastErrMsg
End Function








