VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR511"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport
Private mOverleyY As Long
Private Const MODULE_NAME = "clsRptEMSR511"
Private Const SCREEN_ID = "EMSR511"
Private Const TITLE_NAME = "รายงานประวัติการซ่อมปรับปรุงสภาพเครื่องจักรกลรายคัน"

Private Const C_ORIENTATION = orLandscape
Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25" & VSP_NEW_LINE
Private Const COLUMN_FORMAT  As String = "^4|^10|^10|^10|^10" & VSP_NEW_LINE
Private Const COLUMN_FORMAT405_D  As String = "^4|^15|^10|^15" & VSP_NEW_LINE
Private Const COLUMN_FORMAT405_DATA  As String = "^4|<15|^10|<15" & VSP_NEW_LINE

Private Const COLUMN_FORMAT104_HEADER  As String = "^4|^4|^8|^5|^7|^7|^10|^3|^4|^5|^5|^6|^4|^4|^7|^8" & VSP_NEW_LINE
Private Const COLUMN_FORMAT104_DATA  As String = "^4|^4|<8|^5|<7|<7|<10|>3|^4|>5|>5|>6|>4|>4|>7|>8" & VSP_NEW_LINE

Private Const COLUMN_EA2_HEADER  As String = "^5|^8|^32|^10|^6|^9|^15|^15" & VSP_NEW_LINE
Private Const COLUMN_EA2_DATA  As String = "^5|<8|<32|<10|^6|>9|>15|^15" & VSP_NEW_LINE

Private Const COLUMN_ORG_ID  As String = "<4|96" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "^4|<10|^10|<10|>10" & VSP_NEW_LINE
Private Const HEADER_FORMAT  As String = "<5|<30|<5|<10|<5|<20|<5|<20" & VSP_NEW_LINE

Private Const High2LineFont12 = 600
Private Const HighPrintTotal = 1808    'ได้จากการคำนวน

'Private Const CONST_COL_DATA_F601 = 8
'Private Const CONST_COL_DATA_F601_D = 5
'Private Const CONST_COL_DATA_F405 = 9
Private Const CONST_ADJ_Y = 100
Private mArray_DATA_F601 As CGrdArray
Private mArray_DATA_F601_D As CGrdArray

Private mArray_DATA_F405_COUNT As CGrdArray
Private mArray_DATA_F405 As CGrdArray
Private mArray_DATA_F405_D As CGrdArray

Private mArray_DATA_F104 As CGrdArray
Private mArray_DATA_F104_D As CGrdArray

Private mArray_DATA_EA2 As CGrdArray
Private mArray_DATA_EA2_D As CGrdArray

Private IN_HEADER As HEADER_MODE
Private Enum HEADER_MODE
   NONE = 0
   F601_D
   F405_D
   F104_D
   EA2_D
End Enum

Private Enum COL_DATA_F601
   REPAIR_REQ_ID = 0
   F601_NO
   F601_DATE
   F601_IN_REPAIR_DATE
   F601_IN_METER_D
   F601_OUT_REPAIR_DATE
   F601_OUT_METER_D
   COL_DATA_F601_COL_CNT
End Enum

Private Enum COL_DATA_F601_D
   REPAIR_REQ_ID = 0
   REPAIR_DESC
   EQ_SYSTEM_CODE
   EQ_SYSTEM_NAME
   ESTIMATE_EXPENSE
   COL_DATA_F601_D_COL_CNT
End Enum

Private Enum COL_DATA_F405
   REPAIR_REQ_ID = 0
   REPAIR_ORDER_ID
   F405_NO
   F405_START_DATE
   F405_END_DATE
   ESTIMATE_PART_PRICE
   ESTIMATE_EFFORT_PRICE
   ACTUAL_PART_PRICE
   ACTUAL_EFFORT_PRICE
   COL_DATA_F405_COL_CNT
End Enum

Private Enum COL_DATA_F405_D
   REPAIR_ORDER_ID = 0
   REPAIR_DESC
   EQ_SYSTEM_CODE
   EQ_SYSTEM_NAME
   COL_DATA_F405_D_COL_CNT
End Enum

Private Enum COL_DATA_F104
   REPAIR_ORDER_ID = 0
   PART_REQ_ID
   f104_no
   f104_date
   ACTUAL_PART_PRICE
   COL_DATA_F104_COL_CNT
End Enum

Private Enum COL_DATA_F104_D
   PART_REQ_ID = 0
   EQ_SYSTEM_CODE
   EQ_SYSTEM_NAME
   make_code
   MAKE_NAME
   PART_CODE
   PART_NAME
   PART_TYPE_CODE
   UNIT_SHORT_NAME
   Quantity
   QUANTITY_STOCK
   QUANTITY_NEW
   RETURN_QUANTITY
   UNIT_PRICE
   COL_DATA_F104_D_COL_CNT
End Enum

Private Enum COL_DATA_EA2
   REPAIR_ORDER_ID = 0
   SERVICE_PRIVATE_ID
   SERVICE_DOC_NO
   START_DATE
   CLOSE_DATE
   SUM_PRICE
   OTHER_PRICE
   COL_DATA_EA2_COL_CNT
End Enum

Private Enum COL_DATA_EA2_D
   SERVICE_PRIVATE_ID = 0
   FLAG_PART
   SERVICE_PRIVATE_DESC
   PART_NO
   PART_CODE
   PART_QUANTITY
   PRICE
   FINISH_DATE
   COL_DATA_EA2_D_COL_CNT
End Enum


Dim DOH_NO As String
Dim EQ_TYPE_NAME As String
Dim EQ_MAKE_NAME As String
Dim EQ_MODEL_NAME As String

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mExcel As Object
Private mParam As New Collection

Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean

Private mArray As CGrdArray
Private m_PWidth As Long
Private m_LWidth As Long
Private RowCount As Long
Private flagLastRec As Boolean

Private Part_Cost As String
Private Repair_Cost As String
Private Labur_Cost As String
Private Last_Total As String

Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CGrdArray
   Set mArray_DATA_F601 = New CGrdArray
   Set mArray_DATA_F601_D = New CGrdArray
   Set mArray_DATA_F405 = New CGrdArray
   Set mArray_DATA_F405_D = New CGrdArray
   Set mArray_DATA_F104 = New CGrdArray
   Set mArray_DATA_F104_D = New CGrdArray
   Set mArray_DATA_EA2 = New CGrdArray
   Set mArray_DATA_EA2_D = New CGrdArray
   
   If Not Operate(errcode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
   Previews = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings
Dim strDate As String
Dim pCol() As Long
Dim sTableHead As String
   With mVSP
   
      strFontName = .FontName
      intFSize = .fontSize
      blnFBold = .fontBold
      blnFUnderLine = .FontUnderline
      tblBorder = .TableBorder
   
      If Not mblnNewPage Then Exit Sub
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
      
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
   
      ' ROW 1
      .FontName = G_FONTNAMETOP
   
      strDate = Left$(GetServerUserDate(True), 16)
      
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME & "|" & VSP_NEW_LINE, pCol(), , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
   
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "||" & "วันที่พิมพ์ " & mParam("DATETIME") & VSP_NEW_LINE, pCol(), , , , , , True)
'      Call PrintHeader
'      Call Print_DATA_F601
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If .CancelPrintFile Then .CancelPrintFile = False
         End If
      End If
   
   If IN_HEADER = HEADER_MODE.F601_D Then
      tblBorder = mVSP.TableBorder
      mVSP.TableBorder = tbAll
      mVSP.FontName = G_SRH_FONTNAMEHEADER
      mVSP.fontSize = G_SRH_FONTSIZEHEADER
      mVSP.fontBold = G_SRH_FONTBOLDHEADER
      sTableHead = "ลำดับที่|รายการที่ตรวจสอบ / ซ่อม|รหัสระบบ|ส่วนหรือระบบ|ประมาณราคาซ่อม" & VSP_NEW_LINE
      Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())
'      mVSP.TableBorder = tbNone
   End If
   
   If IN_HEADER = HEADER_MODE.F405_D Then
      tblBorder = mVSP.TableBorder
      mVSP.TableBorder = tbAll
      mVSP.FontName = G_SRH_FONTNAMEHEADER
      mVSP.fontSize = G_SRH_FONTSIZEHEADER
      mVSP.fontBold = G_SRH_FONTBOLDHEADER
      sTableHead = "ลำดับที่|รายการที่ตรวจสอบ / ซ่อม|รหัสระบบ|ส่วนหรือระบบ" & VSP_NEW_LINE
      Call mVSP.AddTable(COLUMN_FORMAT405_D, "", sTableHead, pCol())
'      mVSP.TableBorder = tbNone
   End If
   
   If IN_HEADER = HEADER_MODE.F104_D Then
      tblBorder = mVSP.TableBorder
      mVSP.TableBorder = tbAll
      mVSP.FontName = G_SRH_FONTNAMEHEADER
      mVSP.fontSize = G_SRH_FONTSIZEHEADER
      mVSP.fontBold = G_SRH_FONTBOLDHEADER
      Call mVSP.StartTable
      sTableHead = "ลำดับที่|รหัสระบบ|ส่วนหรือระบบ|รหัสยี่ห้อ|ชื่อยี่ห้อ|หมายเลขพัสดุ|ชื่อพัสดุ|รหัสพัสดุ|หน่วยนับ|จำนวนที่ขอเบิก|จากคลัง|โดยซื้อใหม่|คืน|ใช้จริง|ราคาต่อหน่วย|ราคารวม" & VSP_NEW_LINE
      Call mVSP.AddTable(COLUMN_FORMAT104_HEADER, "", sTableHead, pCol())
      sTableHead = "||||||||||จากคลัง|โดยซื้อใหม่||||" & VSP_NEW_LINE
      Call mVSP.AddTable(COLUMN_FORMAT104_HEADER, "", sTableHead, pCol())
      Call mVSP.TableCell(2, tcColSpan, 1, 11)
      Call mVSP.TableCell(2, tcRowSpan, 1, 1)
      Call mVSP.TableCell(2, tcRowSpan, 1, 2)
      Call mVSP.TableCell(2, tcRowSpan, 1, 3)
      Call mVSP.TableCell(2, tcRowSpan, 1, 4)
      Call mVSP.TableCell(2, tcRowSpan, 1, 5)
      Call mVSP.TableCell(2, tcRowSpan, 1, 6)
      Call mVSP.TableCell(2, tcRowSpan, 1, 7)
      Call mVSP.TableCell(2, tcRowSpan, 1, 8)
      Call mVSP.TableCell(2, tcRowSpan, 1, 9)
      Call mVSP.TableCell(2, tcRowSpan, 1, 10)
      Call mVSP.TableCell(2, tcRowSpan, 1, 13)
      Call mVSP.TableCell(2, tcRowSpan, 1, 14)
      Call mVSP.TableCell(2, tcRowSpan, 1, 15)
      Call mVSP.TableCell(2, tcRowSpan, 1, 16)
      Call mVSP.TableCell(" จำนวนที่จ่าย ", tcText, 1, 11)
      Call mVSP.EndTable
'      mVSP.TableBorder = tbNone
   End If
   
   If IN_HEADER = HEADER_MODE.EA2_D Then
      tblBorder = mVSP.TableBorder
      mVSP.TableBorder = tbAll
      mVSP.FontName = G_SRH_FONTNAMEHEADER
      mVSP.fontSize = G_SRH_FONTSIZEHEADER
      mVSP.fontBold = G_SRH_FONTBOLDHEADER
      sTableHead = "ลำดับที่|ประเภท|รายละเอียด|หมายเลขพัสดุ|รหัสพัสดุ|จำนวน|ราคา|วันที่แล้วเสร็จ" & VSP_NEW_LINE
      Call mVSP.AddTable(COLUMN_EA2_HEADER, "", sTableHead, pCol())
'      mVSP.TableBorder = tbNone
   End If
   
      .FontName = strFontName
      .fontSize = intFSize
      .fontBold = blnFBold
      .FontUnderline = blnFUnderLine
'      .TableBorder = tblBorder
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim LineDohNo As String
Dim LineEQ As String
Dim y1 As Long
LineDohNo = "<5|<11|^10|^3|<3|^10|^3|<3|^10|^42" & VSP_NEW_LINE
LineEQ = "<5|<10|^18|^1|<3|^13|^1|<3|^16|^30" & VSP_NEW_LINE
'<5|<30|<5|<10|<5|<20|<5|<20;"
   Dim pCol() As Long
'   mVSP.TableBorder = tbAll
   Call mVSP.AddTable(HEADER_FORMAT, "", "|||||||" & VSP_NEW_LINE, pCol(), , , , , , True)
   Call mVSP.AddTable(LineDohNo, "", "|หมายเลขเครื่องจักรกล|" & DOH_NO & "|||||||" & VSP_NEW_LINE, pCol(), , , , , , True)
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineDohNo, 3, 3)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
   
   Call mVSP.AddTable(LineEQ, "", "|ประเภทเครื่องจักรกล|" & EQ_TYPE_NAME & "||ยี่ห้อ|" & EQ_MAKE_NAME & "||รุ่น|" & EQ_MODEL_NAME & "|" & VSP_NEW_LINE, pCol(), , , , , , True)
   mVSP.penStyle = psDot
   y1 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineEQ, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineEQ, 6, 6)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineEQ, 9, 9)
   mVSP.currentY = y1
   mVSP.penStyle = psSolid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub

Private Sub Print_DATA_TOTAL()
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings

Dim sFormats(5) As String
Dim sTableHead As String
Dim lpos() As Long
Dim pCol() As Long
Dim dblLastY As Double
Dim y2 As Double
Dim LinePART As String
Dim LineTotal As String

LinePART = "<10|<8|^13|^1|<6|^10|^1|<4|^10|^37" & VSP_NEW_LINE
LineTotal = "<10|<3|^13|^74" & VSP_NEW_LINE

Dim i As Long
   IN_HEADER = HEADER_MODE.NONE
   If Not mblnPrintHeader Then Exit Sub
   mVSP.TableBorder = tbNone
   
   Call mVSP.AddTable(LinePART, "", "|||||||||" & VSP_NEW_LINE, pCol(), , , , , , True)
      
   Call mVSP.AddTable(LinePART, "", "|สรุป ราคาอะไหล่|" & Format_Number(Part_Cost, 2, True) & "||ค่าจ้างซ่อม|" & Format_Number(Repair_Cost, 2, True) & "||ค่าแรง|" & Format_Number(Labur_Cost, 2, True) & "|" & VSP_NEW_LINE, pCol(), , , , , , True)
   mVSP.penStyle = psDot
   y2 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, pCol(), LinePART, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LinePART, 6, 6)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LinePART, 9, 9)
   mVSP.currentY = y2
   mVSP.penStyle = psSolid
   
   Last_Total = val(Part_Cost) + val(Repair_Cost) + val(Labur_Cost)
   Call mVSP.AddTable(LineTotal, "", "|รวม|" & Format_Number(Last_Total, 2, True) & "|" & VSP_NEW_LINE, pCol(), , , , , , True)
   mVSP.penStyle = psDot
   y2 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 90
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineTotal, 3, 3)
   mVSP.currentY = y2
   mVSP.penStyle = psSolid
   
   mVSP.TableBorder = tbNone

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_DATA_TOTAL")
   err.Raise gErrhandler.LastErrNo, "Print_DATA_TOTAL", gErrhandler.LastErrMsg
End Sub

Private Sub Print_DATA_EA2(ByVal index As Long)
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings

Dim sFormats(5) As String
Dim sTableHead As String
Dim lpos() As Long
Dim pCol() As Long
Dim dblLastY As Double
Dim y2 As Double
Dim LineEA2 As String
Dim LineTotal As String

LineEA2 = "<5|<6|^13|^1|<7|^10|^1|<7|^10|^40" & VSP_NEW_LINE
LineTotal = "<5|<5|^10|^2|<6|^10|^62" & VSP_NEW_LINE

Dim i As Long
   IN_HEADER = NONE
   If mVSP.currentY + (2 * High2LineFont12) + HighPrintTotal > mVSP.PageHeight - mVSP.MarginBottom Then
      mVSP.NewPage
   End If
   IN_HEADER = HEADER_MODE.EA2_D
   If Not mblnPrintHeader Then Exit Sub
   mVSP.TableBorder = tbNone
   Call mVSP.AddTable(LineEA2, "", "|EA2 เลขที่|" & mArray_DATA_EA2(index, COL_DATA_EA2.SERVICE_DOC_NO) & "||วันที่เริ่มงาน|" & mArray_DATA_EA2(index, COL_DATA_EA2.START_DATE) & "||วันที่ปิดงาน|" & mArray_DATA_EA2(index, COL_DATA_EA2.START_DATE) & "|" & VSP_NEW_LINE, pCol(), , , , , , True)
   mVSP.penStyle = psDot
   y2 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineEA2, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineEA2, 6, 6)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineEA2, 9, 9)
   mVSP.currentY = y2
   mVSP.penStyle = psSolid
   
   Call mVSP.AddTable(LineTotal, "", "|รวมราคา|" & mArray_DATA_EA2(index, COL_DATA_EA2.SUM_PRICE) & "||ราคาอื่นๆ|" & mArray_DATA_EA2(index, COL_DATA_EA2.OTHER_PRICE) & "|" & VSP_NEW_LINE, pCol(), , , , , , True)
   mVSP.penStyle = psDot
   y2 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 90
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineTotal, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineTotal, 6, 6)
   mVSP.currentY = y2
   mVSP.penStyle = psSolid
   
   tblBorder = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   mVSP.FontName = G_SRH_FONTNAMEHEADER
   mVSP.fontSize = G_SRH_FONTSIZEHEADER
   mVSP.fontBold = G_SRH_FONTBOLDHEADER
   sTableHead = "ลำดับที่|ประเภท|รายละเอียด|หมายเลขพัสดุ|รหัสพัสดุ|จำนวน|ราคา|วันที่แล้วเสร็จ" & VSP_NEW_LINE
   Call mVSP.AddTable(COLUMN_EA2_HEADER, "", sTableHead, pCol())

   mVSP.TableBorder = tbNone

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_DATA_EA2")
   err.Raise gErrhandler.LastErrNo, "Print_DATA_EA2", gErrhandler.LastErrMsg
End Sub

Private Sub Print_DATA_F601(ByVal index As Long)
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings

Dim sFormats(5) As String
Dim sTableHead As String
Dim lpos() As Long
Dim pCol() As Long
Dim dblLastY As Double
Dim y2 As Double
Dim LineP6_01 As String
Dim LineRepair As String
LineP6_01 = "<5|<7|^18|^4|<3|^13|^1|<3|^16|^30" & VSP_NEW_LINE
LineRepair = "<5|<7|^10|^1|<7|^10|^1|<7|^10|^1|<8|^10|^23" & VSP_NEW_LINE
Dim i As Long
   Call PrintHeader
   If index > 1 Then
      IN_HEADER = NONE
      Part_Cost = 0
      Repair_Cost = 0
      Labur_Cost = 0
               
      mVSP.NewPage
   End If
   IN_HEADER = HEADER_MODE.F601_D
   If Not mblnPrintHeader Then Exit Sub
   
   Call mVSP.AddTable(LineP6_01, "", "|พ. 6-01 เลขที่|" & mArray_DATA_F601(index, COL_DATA_F601.F601_NO) & "||วันที่|" & mArray_DATA_F601(index, COL_DATA_F601.F601_DATE) & "||||" & VSP_NEW_LINE, pCol(), , , , , , True)
   mVSP.penStyle = psDot
   y2 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineP6_01, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineP6_01, 6, 6)
   mVSP.currentY = y2
   mVSP.penStyle = psSolid
   
   Call mVSP.AddTable(LineRepair, "", "|วันที่เข้าซ่อม|" & mArray_DATA_F601(index, COL_DATA_F601.F601_IN_REPAIR_DATE) & "||มิเตอร์เข้าซ่อม|" & mArray_DATA_F601(index, COL_DATA_F601.F601_IN_METER_D) & "||วันที่ซ่อมเสร็จ|" & mArray_DATA_F601(index, COL_DATA_F601.F601_OUT_REPAIR_DATE) & "||มิเตอร์ซ่อมเสร็จ|" & mArray_DATA_F601(index, COL_DATA_F601.F601_OUT_METER_D) & "|" & VSP_NEW_LINE, pCol(), , , , , , True)
   mVSP.penStyle = psDot
   y2 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 90
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineRepair, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineRepair, 6, 6)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineRepair, 9, 9)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineRepair, 12, 12)
   mVSP.currentY = y2
   mVSP.penStyle = psSolid
   
   tblBorder = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   mVSP.FontName = G_SRH_FONTNAMEHEADER
   mVSP.fontSize = G_SRH_FONTSIZEHEADER
   mVSP.fontBold = G_SRH_FONTBOLDHEADER
   sTableHead = "ลำดับที่|รายการที่ตรวจสอบ / ซ่อม|รหัสระบบ|ส่วนหรือระบบ|ประมาณราคาซ่อม" & VSP_NEW_LINE
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())

   mVSP.TableBorder = tbNone

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_DATA_F601")
   err.Raise gErrhandler.LastErrNo, "Print_DATA_F601", gErrhandler.LastErrMsg
End Sub

Private Sub Print_DATA_F405(ByVal index As Long)
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings
Dim sFormats(5) As String
Dim sTableHead As String
Dim lpos() As Long
Dim pCol() As Long
Dim dblLastY As Double
Dim y2 As Double
Dim i As Long
Dim LineP4_05NO As String
Dim LineEsRepair As String
Dim LineRealRepair As String
LineP4_05NO = "<5|<7|^10|^1|<3|^10|^1|<7|^10|^1|<8|^10|^27" & VSP_NEW_LINE
LineEsRepair = "^5|<16|^15|^1|<4|^15|^44" & VSP_NEW_LINE
LineRealRepair = "^5|<15|^15|^2|<4|^15|^44" & VSP_NEW_LINE
   IN_HEADER = NONE
   If mVSP.currentY + (3 * High2LineFont12) + HighPrintTotal > mVSP.PageHeight - mVSP.MarginBottom Then
      mVSP.NewPage
   End If
IN_HEADER = HEADER_MODE.F405_D
   If Not mblnPrintHeader Then Exit Sub
mVSP.TableBorder = tbNone
   Call mVSP.AddTable(LineP4_05NO, "", "|พ. 4-05 เลขที่|" & mArray_DATA_F405(index, COL_DATA_F405.F405_NO) & "||วันที่|" & mArray_DATA_F405(index, COL_DATA_F405.F405_START_DATE) & "||วันที่เริ่มงาน|" & mArray_DATA_F405(index, COL_DATA_F405.F405_START_DATE) & "||วันที่แล้วเสร็จ|" & mArray_DATA_F405(index, COL_DATA_F405.F405_END_DATE) & "|" & VSP_NEW_LINE, pCol(), , , , , , True)
   mVSP.penStyle = psDot
   y2 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 90
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineP4_05NO, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineP4_05NO, 6, 6)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineP4_05NO, 9, 9)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineP4_05NO, 12, 12)
   mVSP.currentY = y2
   mVSP.penStyle = psSolid
   
   Call mVSP.AddTable(LineEsRepair, "", "|ประมาณการซ่อม ค่าอะไหล่และวัสดุ|" & Format(mArray_DATA_F405(index, COL_DATA_F405.ESTIMATE_PART_PRICE), "#,##0.00") & "||ค่าแรง|" & Format(mArray_DATA_F405(index, COL_DATA_F405.ESTIMATE_EFFORT_PRICE), "#,##0.00") & "|" & VSP_NEW_LINE, pCol(), , , , , , True)
   mVSP.penStyle = psDot
   y2 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 90
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineEsRepair, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineEsRepair, 6, 6)
   mVSP.currentY = y2
   mVSP.penStyle = psSolid
   
   Call mVSP.AddTable(LineRealRepair, "", "|ค่าใช้จ่ายจริง ค่าอะไหล่และวัสดุ|" & Format(mArray_DATA_F405(index, COL_DATA_F405.ACTUAL_PART_PRICE), "#,##0.00") & "||ค่าแรง|" & Format(mArray_DATA_F405(index, COL_DATA_F405.ACTUAL_EFFORT_PRICE), "#,##0.00") & "|" & VSP_NEW_LINE, pCol(), , , , , , True)
   mVSP.penStyle = psDot
   y2 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 90
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineRealRepair, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineRealRepair, 6, 6)
   mVSP.currentY = y2
   mVSP.penStyle = psSolid
   
   tblBorder = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   mVSP.FontName = G_SRH_FONTNAMEHEADER
   mVSP.fontSize = G_SRH_FONTSIZEHEADER
   mVSP.fontBold = G_SRH_FONTBOLDHEADER
   sTableHead = "ลำดับที่|รายการที่ตรวจสอบ / ซ่อม|รหัสระบบ|ส่วนหรือระบบ" & VSP_NEW_LINE
   Call mVSP.AddTable(COLUMN_FORMAT405_D, "", sTableHead, pCol())

   mVSP.TableBorder = tbNone

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_DATA_F405")
   err.Raise gErrhandler.LastErrNo, "Print_DATA_F405", gErrhandler.LastErrMsg
End Sub

Private Sub Print_DATA_F104(ByVal index As Long)
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings

Dim sFormats(5) As String
Dim sTableHead As String
Dim lpos() As Long
Dim pCol() As Long
Dim dblLastY As Double
Dim y2 As Double
Dim LineP1_04 As String
Dim LineTotal As String

LineP1_04 = "<5|<8|^15|^1|<3|^13|^55" & VSP_NEW_LINE
LineTotal = "<5|<5|^10|^80" & VSP_NEW_LINE

Dim i As Long
   IN_HEADER = NONE
   If mVSP.currentY + (2 * High2LineFont12) + HighPrintTotal > mVSP.PageHeight - mVSP.MarginBottom Then
      mVSP.NewPage
   End If
   IN_HEADER = HEADER_MODE.F104_D
   If Not mblnPrintHeader Then Exit Sub
   mVSP.TableBorder = tbNone
   Call mVSP.AddTable(LineP1_04, "", "|พ. 1-04 เลขที่|" & mArray_DATA_F104(index, COL_DATA_F104.f104_no) & "||วันที่|" & mArray_DATA_F104(index, COL_DATA_F104.f104_date) & "|" & VSP_NEW_LINE, pCol(), , , , , , True)
   mVSP.penStyle = psDot
   y2 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 90
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineP1_04, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineP1_04, 6, 6)
   mVSP.currentY = y2
   mVSP.penStyle = psSolid
   
   Call mVSP.AddTable(LineTotal, "", "|รวมราคา|" & Format_Number(mArray_DATA_F104(index, COL_DATA_F104.ACTUAL_PART_PRICE), 2, True) & "|" & VSP_NEW_LINE, pCol(), , , , , , True)
   mVSP.penStyle = psDot
   y2 = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 90
   Call DrawLineHorizonSpecial(mVSP, pCol(), LineTotal, 3, 3)
   mVSP.currentY = y2
   mVSP.penStyle = psSolid
   
   tblBorder = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   mVSP.FontName = G_SRH_FONTNAMEHEADER
   mVSP.fontSize = G_SRH_FONTSIZEHEADER
   mVSP.fontBold = G_SRH_FONTBOLDHEADER
   
   Call mVSP.StartTable
   
   sTableHead = "ลำดับที่|รหัสระบบ|ส่วนหรือระบบ|รหัสยี่ห้อ|ชื่อยี่ห้อ|หมายเลขพัสดุ|ชื่อพัสดุ|รหัสพัสดุ|หน่วยนับ|จำนวนที่ขอเบิก|จากคลัง|โดยซื้อใหม่|คืน|ใช้จริง|ราคาต่อหน่วย|ราคารวม" & VSP_NEW_LINE
   Call mVSP.AddTable(COLUMN_FORMAT104_HEADER, "", sTableHead, pCol())
   sTableHead = "||||||||||จากคลัง|โดยซื้อใหม่||||" & VSP_NEW_LINE
   Call mVSP.AddTable(COLUMN_FORMAT104_HEADER, "", sTableHead, pCol())
   
   Call mVSP.TableCell(2, tcColSpan, 1, 11)
   
   Call mVSP.TableCell(2, tcRowSpan, 1, 1)
   Call mVSP.TableCell(2, tcRowSpan, 1, 2)
   Call mVSP.TableCell(2, tcRowSpan, 1, 3)
   Call mVSP.TableCell(2, tcRowSpan, 1, 4)
   Call mVSP.TableCell(2, tcRowSpan, 1, 5)
   Call mVSP.TableCell(2, tcRowSpan, 1, 6)
   Call mVSP.TableCell(2, tcRowSpan, 1, 7)
   Call mVSP.TableCell(2, tcRowSpan, 1, 8)
   Call mVSP.TableCell(2, tcRowSpan, 1, 9)
   Call mVSP.TableCell(2, tcRowSpan, 1, 10)
   
   Call mVSP.TableCell(2, tcRowSpan, 1, 13)
   Call mVSP.TableCell(2, tcRowSpan, 1, 14)
   Call mVSP.TableCell(2, tcRowSpan, 1, 15)
   Call mVSP.TableCell(2, tcRowSpan, 1, 16)
   
   Call mVSP.TableCell(" จำนวนที่จ่าย ", tcText, 1, 11)
   
   Call mVSP.EndTable
   
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_DATA_F104")
   err.Raise gErrhandler.LastErrNo, "Print_DATA_F104", gErrhandler.LastErrMsg
End Sub

Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim k As Long
Dim z As Long
Dim seq As Long
Dim strprint As String
Dim pCol() As Long
Dim Row_id As Long
Dim Used As Long
Dim TOTAL_PRICE As Long
   Operate = False


   If Not GetData(errcode) Then GoTo BEFORE_EXIT
   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP

      m_PWidth = .PageWidth
      m_LWidth = m_PWidth - .MarginLeft - .MarginRight

      .FontName = G_FONTNAMEDETAIL
      .fontSize = 12 'G_FONTSIZEDETAIL
      .fontBold = G_FONTBOLDDETAIL

      flagLastRec = False
      .StartDoc
      
      '****** F601
      For i = 1 To mArray_DATA_F601.ItemCount
         Call Print_DATA_F601(i)
         
         '****** F601_D
         seq = 1
         For j = 1 To mArray_DATA_F601_D.ItemCount
            If mArray_DATA_F601(i, COL_DATA_F601.REPAIR_REQ_ID) = mArray_DATA_F601_D(j, COL_DATA_F601_D.REPAIR_REQ_ID) Then
               Row_id = Row_id + 1
               .TableBorder = tbAll
               strprint = Format(seq, "#,##0") & "|" & _
               mArray_DATA_F601_D(j, COL_DATA_F601_D.REPAIR_DESC) & "|" & _
               mArray_DATA_F601_D(j, COL_DATA_F601_D.EQ_SYSTEM_CODE) & "|" & _
               mArray_DATA_F601_D(j, COL_DATA_F601_D.EQ_SYSTEM_NAME) & "|" & _
               Format(mArray_DATA_F601_D(j, COL_DATA_F601_D.ESTIMATE_EXPENSE), "#,##0.00") & VSP_NEW_LINE

               Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
               .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
               
               seq = seq + 1
            End If
         Next j
         
         '****** F405
         For j = 1 To mArray_DATA_F405.ItemCount
            If mArray_DATA_F601(i, COL_DATA_F601.REPAIR_REQ_ID) = mArray_DATA_F405(j, COL_DATA_F405.REPAIR_REQ_ID) Then
               Call Print_DATA_F405(j)
               '****** F405_D
               seq = 1
               For k = 1 To mArray_DATA_F405_D.ItemCount
                  If mArray_DATA_F405(j, COL_DATA_F405.REPAIR_ORDER_ID) = mArray_DATA_F405_D(k, COL_DATA_F405_D.REPAIR_ORDER_ID) Then
                     Row_id = Row_id + 1
                     .TableBorder = tbAll
                     strprint = Format(seq, "#,##0") & "|" & _
                     mArray_DATA_F405_D(k, COL_DATA_F405_D.REPAIR_DESC) & "|" & _
                     mArray_DATA_F405_D(k, COL_DATA_F405_D.EQ_SYSTEM_CODE) & "|" & _
                     mArray_DATA_F405_D(k, COL_DATA_F405_D.EQ_SYSTEM_NAME) & VSP_NEW_LINE

                     Call .AddTable(COLUMN_FORMAT405_DATA, "", strprint, pCol(), , , , , , True)
                     .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
                     
                     seq = seq + 1
                  End If
               Next k
               
               '****** F104
               For k = 1 To mArray_DATA_F104.ItemCount
                  If mArray_DATA_F405(j, COL_DATA_F405.REPAIR_ORDER_ID) = mArray_DATA_F104(k, COL_DATA_F104.REPAIR_ORDER_ID) Then
                     Call Print_DATA_F104(k)
                     '****** F104_D
                     seq = 1
                     For z = 1 To mArray_DATA_F104_D.ItemCount
                        If mArray_DATA_F104(k, COL_DATA_F104.PART_REQ_ID) = mArray_DATA_F104_D(z, COL_DATA_F104_D.PART_REQ_ID) Then
                           Row_id = Row_id + 1
                           .TableBorder = tbAll
                           Used = val(mArray_DATA_F104_D(z, COL_DATA_F104_D.Quantity)) - val(mArray_DATA_F104_D(z, COL_DATA_F104_D.RETURN_QUANTITY))
                           TOTAL_PRICE = Used * val(mArray_DATA_F104_D(z, COL_DATA_F104_D.UNIT_PRICE))
                           strprint = Format(seq, "#,##0") & "|" & _
                           mArray_DATA_F104_D(z, COL_DATA_F104_D.EQ_SYSTEM_CODE) & "|" & _
                           mArray_DATA_F104_D(z, COL_DATA_F104_D.EQ_SYSTEM_NAME) & "|" & _
                           mArray_DATA_F104_D(z, COL_DATA_F104_D.make_code) & "|" & _
                           mArray_DATA_F104_D(z, COL_DATA_F104_D.MAKE_NAME) & "|" & _
                           mArray_DATA_F104_D(z, COL_DATA_F104_D.PART_CODE) & "|" & _
                           mArray_DATA_F104_D(z, COL_DATA_F104_D.PART_NAME) & "|" & _
                           mArray_DATA_F104_D(z, COL_DATA_F104_D.PART_TYPE_CODE) & "|" & _
                           mArray_DATA_F104_D(z, COL_DATA_F104_D.UNIT_SHORT_NAME) & "|" & _
                           mArray_DATA_F104_D(z, COL_DATA_F104_D.Quantity) & "|" & _
                           mArray_DATA_F104_D(z, COL_DATA_F104_D.QUANTITY_STOCK) & "|" & _
                           mArray_DATA_F104_D(z, COL_DATA_F104_D.QUANTITY_NEW) & "|" & _
                           mArray_DATA_F104_D(z, COL_DATA_F104_D.RETURN_QUANTITY) & "|" & _
                           Format_Number(Used, 0, False) & "|" & _
                           mArray_DATA_F104_D(z, COL_DATA_F104_D.UNIT_PRICE) & "|" & _
                           Format_Number(TOTAL_PRICE, 2, True) & VSP_NEW_LINE
                           
                           Call .AddTable(COLUMN_FORMAT104_DATA, "", strprint, pCol(), , , , , , True)
                           .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
                           
                           seq = seq + 1
                        End If
                     Next z
                  End If
               Next k
               
               '****** EA2
               For k = 1 To mArray_DATA_EA2.ItemCount
                  If mArray_DATA_F405(j, COL_DATA_F405.REPAIR_ORDER_ID) = mArray_DATA_EA2(k, COL_DATA_EA2.REPAIR_ORDER_ID) Then
                     Call Print_DATA_EA2(k)
                     '****** EA2_D
                     seq = 1
                     For z = 1 To mArray_DATA_EA2_D.ItemCount
                        If mArray_DATA_EA2(k, COL_DATA_EA2.SERVICE_PRIVATE_ID) = mArray_DATA_EA2_D(z, COL_DATA_EA2_D.SERVICE_PRIVATE_ID) Then
                           Row_id = Row_id + 1
                           .TableBorder = tbAll
                           strprint = Format(seq, "#,##0") & "|" & _
                           mArray_DATA_EA2_D(z, COL_DATA_EA2_D.FLAG_PART) & "|" & _
                           mArray_DATA_EA2_D(z, COL_DATA_EA2_D.SERVICE_PRIVATE_DESC) & "|" & _
                           mArray_DATA_EA2_D(z, COL_DATA_EA2_D.PART_NO) & "|" & _
                           mArray_DATA_EA2_D(z, COL_DATA_EA2_D.PART_CODE) & "|" & _
                           mArray_DATA_EA2_D(z, COL_DATA_EA2_D.PART_QUANTITY) & "|" & _
                           mArray_DATA_EA2_D(z, COL_DATA_EA2_D.PRICE) & "|" & _
                           mArray_DATA_EA2_D(z, COL_DATA_EA2_D.FINISH_DATE) & VSP_NEW_LINE
                           
                           Call .AddTable(COLUMN_EA2_DATA, "", strprint, pCol(), , , , , , True)
                           .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
                           
                           seq = seq + 1
                        End If
                     Next z
                  End If
               Next k
            End If
         Next j
         Call Print_DATA_TOTAL
      Next i
      
      
      
      
      
      flagLastRec = True
      .EndDoc
      Call PrintOverlayPageNo(mVSP, , mOverleyY)
      
   End With

'   With mVSP
'      .Orientation = C_ORIENTATION
'      .MarginTop = G_MARGINTOP
'      .MarginBottom = G_MARGINBOTTOM
'      .MarginLeft = G_MARGINLEFT
'      .MarginRight = G_MARGINRIGHT
'      .TableBorder = tbNone
'
'      m_PWidth = .PageWidth
'      m_LWidth = m_PWidth - .MarginLeft - .MarginRight
'
'      .StartDoc
'      Call Print_DATA_F405
'      .EndDoc
'   End With
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Function

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim Row_F601_D_COUNT As Long
   Dim Row_F405_COUNT As Long
   Dim Row_F405_D_COUNT As Long
   Dim Row_F104_COUNT As Long
   Dim Row_F104_D_COUNT As Long
   Dim Row_EA2_COUNT As Long
   Dim Row_EA2_D_COUNT As Long
   Dim sData As String
   Dim pData() As String
   Dim DATA_F601_D() As String
   Dim DATA_F405() As String
   Dim DATA_F405_D() As String
   Dim DATA_F104() As String
   Dim DATA_F104_D() As String
   Dim DATA_EA2() As String
   Dim DATA_EA2_D() As String
   Dim i As Long
   Dim j As Long
   Dim z As Long
   
   Dim k As Long ''F104
   Dim L As Long ''F401_D
   
   Dim m As Long ''F104
   Dim n As Long ''F104_d
   
   Dim o As Long ''EA2
   Dim p As Long ''EA2_D
   
   Dim TmpName As String
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_DATA_F601 As String
   Dim out_DATA_F601_D As String
   Dim out_DATA_F405 As String
   Dim out_DATA_F405_D As String
   Dim out_DATA_F104 As String
   Dim out_DATA_F104_D As String
   Dim out_DATA_EA2 As String
   Dim out_DATA_EA2_D As String
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_DATA_F601 As Long
   Dim lng_DATA_F601_D As Long
   Dim lng_DATA_F405 As Long
   Dim lng_DATA_F405_D As Long
   Dim lng_DATA_F104 As Long
   Dim lng_DATA_F104_D As Long
   Dim lng_DATA_EA2 As Long
   Dim lng_DATA_EA2_D As Long
   Dim blnEOF As Boolean
   
   Part_Cost = ""
   Repair_Cost = ""
   Labur_Cost = ""
   Last_Total = ""

   Call mArray_DATA_F601.init(COL_DATA_F601.COL_DATA_F601_COL_CNT)
   Call mArray_DATA_F601.Clear
   
   Call mArray_DATA_F601_D.init(COL_DATA_F601_D.COL_DATA_F601_D_COL_CNT)
   Call mArray_DATA_F601_D.Clear
   
   Call mArray_DATA_F405.init(COL_DATA_F405.COL_DATA_F405_COL_CNT)
   Call mArray_DATA_F405.Clear
   
   Call mArray_DATA_F405_D.init(COL_DATA_F405_D.COL_DATA_F405_D_COL_CNT)
   Call mArray_DATA_F405_D.Clear
   
   Call mArray_DATA_F104.init(COL_DATA_F104.COL_DATA_F104_COL_CNT)
   Call mArray_DATA_F104.Clear
   
   Call mArray_DATA_F104_D.init(COL_DATA_F104_D.COL_DATA_F104_D_COL_CNT)
   Call mArray_DATA_F104_D.Clear
   
   Call mArray_DATA_EA2.init(COL_DATA_EA2.COL_DATA_EA2_COL_CNT)
   Call mArray_DATA_EA2.Clear
   
   Call mArray_DATA_EA2_D.init(COL_DATA_EA2_D.COL_DATA_EA2_D_COL_CNT)
   Call mArray_DATA_EA2_D.Clear
   
   GetData = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If mParam("BUDGET_EQUIP_TYPE") <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("DOH_ID") <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_ID", mParam("DOH_ID")) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, "E5_RepEMSR511", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode, errcode) Then
      If errcode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   DOH_NO = Format_Machine(gSASc.SASDGetValue(rcode, "DOH_NO"))
   EQ_TYPE_NAME = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   EQ_MAKE_NAME = gSASc.SASDGetValue(rcode, "EQ_MAKE_NAME")
   EQ_MODEL_NAME = gSASc.SASDGetValue(rcode, "EQ_MODEL_NAME")
   
   lng_DATA_F601 = 1
   lng_DATA_F601_D = 1
   lng_DATA_F405 = 1
   lng_DATA_F405_D = 1
   lng_DATA_F104 = 1
   lng_DATA_F104_D = 1
   lng_DATA_EA2 = 1
   lng_DATA_EA2_D = 1
   
   '****** F601
   RowCount = val(SASDGetValue(gSASc, rcode, "COUNT_DATA_F601"))
   For i = 0 To RowCount - 1
      lng_DATA_F601 = 1
      out_DATA_F601 = SASDGetValue_Array(gSASc, rcode, "DATA_F601", i)
      ReDim pData(0 To COL_DATA_F601.COL_DATA_F601_COL_CNT - 1) As String
      
      pData(COL_DATA_F601.REPAIR_REQ_ID) = Trim$(GetParam(out_DATA_F601, lng_DATA_F601, blnEOF))
      pData(COL_DATA_F601.F601_NO) = Trim$(GetParam(out_DATA_F601, lng_DATA_F601, blnEOF))
      pData(COL_DATA_F601.F601_DATE) = modDate.ThaiShortDate(Trim$(GetParam(out_DATA_F601, lng_DATA_F601, blnEOF)))
      pData(COL_DATA_F601.F601_IN_REPAIR_DATE) = modDate.ThaiShortDate(Trim$(GetParam(out_DATA_F601, lng_DATA_F601, blnEOF)))
      pData(COL_DATA_F601.F601_IN_METER_D) = Trim$(GetParam(out_DATA_F601, lng_DATA_F601, blnEOF))
      pData(COL_DATA_F601.F601_OUT_REPAIR_DATE) = modDate.ThaiShortDate(Trim$(GetParam(out_DATA_F601, lng_DATA_F601, blnEOF)))
      pData(COL_DATA_F601.F601_OUT_METER_D) = Trim$(GetParam(out_DATA_F601, lng_DATA_F601, blnEOF))
      
      mArray_DATA_F601.Add pData
      
      '****** F601_D
      TmpName = "COUNT_DATA_F601_D_" & i
      Row_F601_D_COUNT = val(SASDGetValue(gSASc, rcode, TmpName))
      For j = 0 To Row_F601_D_COUNT - 1
         lng_DATA_F601_D = 1
         TmpName = "DATA_F601_D_" & i & "_" & j
         out_DATA_F601_D = gSASc.SASDGetValue(rcode, TmpName)
         ReDim DATA_F601_D(0 To COL_DATA_F601_D.COL_DATA_F601_D_COL_CNT - 1) As String
         
         DATA_F601_D(COL_DATA_F601_D.REPAIR_REQ_ID) = Trim$(GetParam(out_DATA_F601_D, lng_DATA_F601_D, blnEOF))
         DATA_F601_D(COL_DATA_F601_D.REPAIR_DESC) = Trim$(GetParam(out_DATA_F601_D, lng_DATA_F601_D, blnEOF))
         DATA_F601_D(COL_DATA_F601_D.EQ_SYSTEM_CODE) = Trim$(GetParam(out_DATA_F601_D, lng_DATA_F601_D, blnEOF))
         DATA_F601_D(COL_DATA_F601_D.EQ_SYSTEM_NAME) = Trim$(GetParam(out_DATA_F601_D, lng_DATA_F601_D, blnEOF))
         DATA_F601_D(COL_DATA_F601_D.ESTIMATE_EXPENSE) = Trim$(GetParam(out_DATA_F601_D, lng_DATA_F601_D, blnEOF))

         mArray_DATA_F601_D.Add DATA_F601_D
      Next j
      
      '****** F405
      TmpName = "COUNT_DATA_F405_" & i
      Row_F405_COUNT = val(SASDGetValue(gSASc, rcode, TmpName))
      For j = 0 To Row_F405_COUNT - 1
         lng_DATA_F405 = 1
         TmpName = "DATA_F405_" & i & "_" & j
         out_DATA_F405 = gSASc.SASDGetValue(rcode, TmpName)
         ReDim DATA_F405(0 To COL_DATA_F405.COL_DATA_F405_COL_CNT - 1) As String
         
         DATA_F405(COL_DATA_F405.REPAIR_REQ_ID) = Trim$(GetParam(out_DATA_F405, lng_DATA_F405, blnEOF))
         DATA_F405(COL_DATA_F405.REPAIR_ORDER_ID) = Trim$(GetParam(out_DATA_F405, lng_DATA_F405, blnEOF))
         DATA_F405(COL_DATA_F405.F405_NO) = Trim$(GetParam(out_DATA_F405, lng_DATA_F405, blnEOF))
         DATA_F405(COL_DATA_F405.F405_START_DATE) = modDate.ThaiShortDate(Trim$(GetParam(out_DATA_F405, lng_DATA_F405, blnEOF)))
         DATA_F405(COL_DATA_F405.F405_END_DATE) = modDate.ThaiShortDate(Trim$(GetParam(out_DATA_F405, lng_DATA_F405, blnEOF)))
         DATA_F405(COL_DATA_F405.ESTIMATE_PART_PRICE) = Trim$(GetParam(out_DATA_F405, lng_DATA_F405, blnEOF))
         DATA_F405(COL_DATA_F405.ESTIMATE_EFFORT_PRICE) = Trim$(GetParam(out_DATA_F405, lng_DATA_F405, blnEOF))
         DATA_F405(COL_DATA_F405.ACTUAL_PART_PRICE) = Trim$(GetParam(out_DATA_F405, lng_DATA_F405, blnEOF))
         DATA_F405(COL_DATA_F405.ACTUAL_EFFORT_PRICE) = Trim$(GetParam(out_DATA_F405, lng_DATA_F405, blnEOF))

         Part_Cost = DATA_F405(COL_DATA_F405.ACTUAL_PART_PRICE)
         Labur_Cost = DATA_F405(COL_DATA_F405.ACTUAL_EFFORT_PRICE)
         
         mArray_DATA_F405.Add DATA_F405
         
         '****** F405_D
         TmpName = "COUNT_DATA_F405_D_" & i & "_" & j
         Row_F405_D_COUNT = val(SASDGetValue(gSASc, rcode, TmpName))
         For k = 0 To Row_F405_D_COUNT - 1
            lng_DATA_F405_D = 1
            TmpName = "DATA_F405_D_" & i & "_" & j & "_" & k
            out_DATA_F405_D = gSASc.SASDGetValue(rcode, TmpName)
            ReDim DATA_F405_D(0 To COL_DATA_F405_D.COL_DATA_F405_D_COL_CNT - 1) As String
            
            DATA_F405_D(COL_DATA_F405_D.REPAIR_ORDER_ID) = Trim$(GetParam(out_DATA_F405_D, lng_DATA_F405_D, blnEOF))
            DATA_F405_D(COL_DATA_F405_D.REPAIR_DESC) = Trim$(GetParam(out_DATA_F405_D, lng_DATA_F405_D, blnEOF))
            DATA_F405_D(COL_DATA_F405_D.EQ_SYSTEM_CODE) = Trim$(GetParam(out_DATA_F405_D, lng_DATA_F405_D, blnEOF))
            DATA_F405_D(COL_DATA_F405_D.EQ_SYSTEM_NAME) = Trim$(GetParam(out_DATA_F405_D, lng_DATA_F405_D, blnEOF))
            
            mArray_DATA_F405_D.Add DATA_F405_D
         Next k
      
         '****** F104
         TmpName = "COUNT_DATA_F104_" & i & "_" & j
         Row_F104_COUNT = val(SASDGetValue(gSASc, rcode, TmpName))
         For k = 0 To Row_F104_COUNT - 1
            lng_DATA_F104 = 1
            TmpName = "DATA_F104_" & i & "_" & j & "_" & k
            out_DATA_F104 = gSASc.SASDGetValue(rcode, TmpName)
            ReDim DATA_F104(0 To COL_DATA_F104.COL_DATA_F104_COL_CNT - 1) As String
            
            DATA_F104(COL_DATA_F104.REPAIR_ORDER_ID) = Trim$(GetParam(out_DATA_F104, lng_DATA_F104, blnEOF))
            DATA_F104(COL_DATA_F104.PART_REQ_ID) = Trim$(GetParam(out_DATA_F104, lng_DATA_F104, blnEOF))
            DATA_F104(COL_DATA_F104.f104_no) = Trim$(GetParam(out_DATA_F104, lng_DATA_F104, blnEOF))
            DATA_F104(COL_DATA_F104.f104_date) = Trim$(GetParam(out_DATA_F104, lng_DATA_F104, blnEOF))
            If DATA_F104(COL_DATA_F104.f104_date) <> "" Then
               DATA_F104(COL_DATA_F104.f104_date) = ThaiShortDate(DATA_F104(COL_DATA_F104.f104_date))
            End If
            DATA_F104(COL_DATA_F104.ACTUAL_PART_PRICE) = Trim$(GetParam(out_DATA_F104, lng_DATA_F104, blnEOF))

            mArray_DATA_F104.Add DATA_F104
         
            '****** F104_D
            TmpName = "COUNT_DATA_F104_D_" & i & "_" & j & "_" & k
            Row_F104_D_COUNT = val(SASDGetValue(gSASc, rcode, TmpName))
            For z = 0 To Row_F104_D_COUNT - 1
               lng_DATA_F104_D = 1
               TmpName = "DATA_F104_D_" & i & "_" & j & "_" & k & "_" & z
               out_DATA_F104_D = gSASc.SASDGetValue(rcode, TmpName)
               ReDim DATA_F104_D(0 To COL_DATA_F104_D.COL_DATA_F104_D_COL_CNT - 1) As String
               
               DATA_F104_D(COL_DATA_F104_D.PART_REQ_ID) = Trim$(GetParam(out_DATA_F104_D, lng_DATA_F104_D, blnEOF))
               DATA_F104_D(COL_DATA_F104_D.EQ_SYSTEM_CODE) = Trim$(GetParam(out_DATA_F104_D, lng_DATA_F104_D, blnEOF))
               DATA_F104_D(COL_DATA_F104_D.EQ_SYSTEM_NAME) = Trim$(GetParam(out_DATA_F104_D, lng_DATA_F104_D, blnEOF))
               DATA_F104_D(COL_DATA_F104_D.make_code) = Trim$(GetParam(out_DATA_F104_D, lng_DATA_F104_D, blnEOF))
               DATA_F104_D(COL_DATA_F104_D.MAKE_NAME) = Trim$(GetParam(out_DATA_F104_D, lng_DATA_F104_D, blnEOF))
               DATA_F104_D(COL_DATA_F104_D.PART_CODE) = Trim$(GetParam(out_DATA_F104_D, lng_DATA_F104_D, blnEOF))
               DATA_F104_D(COL_DATA_F104_D.PART_NAME) = Trim$(GetParam(out_DATA_F104_D, lng_DATA_F104_D, blnEOF))
               DATA_F104_D(COL_DATA_F104_D.PART_TYPE_CODE) = Trim$(GetParam(out_DATA_F104_D, lng_DATA_F104_D, blnEOF))
               DATA_F104_D(COL_DATA_F104_D.UNIT_SHORT_NAME) = Trim$(GetParam(out_DATA_F104_D, lng_DATA_F104_D, blnEOF))
               DATA_F104_D(COL_DATA_F104_D.Quantity) = Trim$(GetParam(out_DATA_F104_D, lng_DATA_F104_D, blnEOF))
               DATA_F104_D(COL_DATA_F104_D.QUANTITY_STOCK) = Trim$(GetParam(out_DATA_F104_D, lng_DATA_F104_D, blnEOF))
               DATA_F104_D(COL_DATA_F104_D.QUANTITY_NEW) = Trim$(GetParam(out_DATA_F104_D, lng_DATA_F104_D, blnEOF))
               DATA_F104_D(COL_DATA_F104_D.RETURN_QUANTITY) = Trim$(GetParam(out_DATA_F104_D, lng_DATA_F104_D, blnEOF))
               DATA_F104_D(COL_DATA_F104_D.UNIT_PRICE) = Trim$(GetParam(out_DATA_F104_D, lng_DATA_F104_D, blnEOF))
            
               mArray_DATA_F104_D.Add DATA_F104_D
            Next z
         Next k
      
         '****** EA2
         TmpName = "COUNT_DATA_EA2_" & i & "_" & j
         Row_EA2_COUNT = val(SASDGetValue(gSASc, rcode, TmpName))
         For k = 0 To Row_EA2_COUNT - 1
            lng_DATA_EA2 = 1
            TmpName = "DATA_EA2_" & i & "_" & j & "_" & k
            out_DATA_EA2 = gSASc.SASDGetValue(rcode, TmpName)
            ReDim DATA_EA2(0 To COL_DATA_EA2.COL_DATA_EA2_COL_CNT - 1) As String
         
            DATA_EA2(COL_DATA_EA2.REPAIR_ORDER_ID) = Trim$(GetParam(out_DATA_EA2, lng_DATA_EA2, blnEOF))
            DATA_EA2(COL_DATA_EA2.SERVICE_PRIVATE_ID) = Trim$(GetParam(out_DATA_EA2, lng_DATA_EA2, blnEOF))
            DATA_EA2(COL_DATA_EA2.SERVICE_DOC_NO) = Trim$(GetParam(out_DATA_EA2, lng_DATA_EA2, blnEOF))
            DATA_EA2(COL_DATA_EA2.START_DATE) = Trim$(GetParam(out_DATA_EA2, lng_DATA_EA2, blnEOF))
            If DATA_EA2(COL_DATA_EA2.START_DATE) <> "" Then
               DATA_EA2(COL_DATA_EA2.START_DATE) = ThaiShortDate(DATA_EA2(COL_DATA_EA2.START_DATE))
            End If
            DATA_EA2(COL_DATA_EA2.CLOSE_DATE) = Trim$(GetParam(out_DATA_EA2, lng_DATA_EA2, blnEOF))
            If DATA_EA2(COL_DATA_EA2.CLOSE_DATE) <> "" Then
               DATA_EA2(COL_DATA_EA2.CLOSE_DATE) = ThaiShortDate(DATA_EA2(COL_DATA_EA2.CLOSE_DATE))
            End If
            Repair_Cost = Trim$(GetParam(out_DATA_EA2, lng_DATA_EA2, blnEOF))
            DATA_EA2(COL_DATA_EA2.SUM_PRICE) = Format_Number(Repair_Cost, 2, True)
            DATA_EA2(COL_DATA_EA2.OTHER_PRICE) = Format_Number(Trim$(GetParam(out_DATA_EA2, lng_DATA_EA2, blnEOF)), 2, True)
      
            mArray_DATA_EA2.Add DATA_EA2
         
            '****** EA2_D
            TmpName = "COUNT_DATA_EA2_D_" & i & "_" & j & "_" & k
            Row_EA2_D_COUNT = val(SASDGetValue(gSASc, rcode, TmpName))
            For z = 0 To Row_EA2_D_COUNT - 1
               lng_DATA_EA2_D = 1
               TmpName = "DATA_EA2_D_" & i & "_" & j & "_" & k & "_" & z
               out_DATA_EA2_D = gSASc.SASDGetValue(rcode, TmpName)
               ReDim DATA_EA2_D(0 To COL_DATA_EA2_D.COL_DATA_EA2_D_COL_CNT - 1) As String
               
               DATA_EA2_D(COL_DATA_EA2_D.SERVICE_PRIVATE_ID) = Trim$(GetParam(out_DATA_EA2_D, lng_DATA_EA2_D, blnEOF))
               DATA_EA2_D(COL_DATA_EA2_D.FLAG_PART) = Trim$(GetParam(out_DATA_EA2_D, lng_DATA_EA2_D, blnEOF))
               DATA_EA2_D(COL_DATA_EA2_D.SERVICE_PRIVATE_DESC) = Trim$(GetParam(out_DATA_EA2_D, lng_DATA_EA2_D, blnEOF))
               DATA_EA2_D(COL_DATA_EA2_D.PART_NO) = Trim$(GetParam(out_DATA_EA2_D, lng_DATA_EA2_D, blnEOF))
               DATA_EA2_D(COL_DATA_EA2_D.PART_CODE) = Trim$(GetParam(out_DATA_EA2_D, lng_DATA_EA2_D, blnEOF))
               DATA_EA2_D(COL_DATA_EA2_D.PART_QUANTITY) = Trim$(GetParam(out_DATA_EA2_D, lng_DATA_EA2_D, blnEOF))
               DATA_EA2_D(COL_DATA_EA2_D.PRICE) = Format_Number(Trim$(GetParam(out_DATA_EA2_D, lng_DATA_EA2_D, blnEOF)), 2, True)
               DATA_EA2_D(COL_DATA_EA2_D.FINISH_DATE) = Trim$(GetParam(out_DATA_EA2_D, lng_DATA_EA2_D, blnEOF))
               If DATA_EA2_D(COL_DATA_EA2_D.FINISH_DATE) <> "" Then
                  DATA_EA2_D(COL_DATA_EA2_D.FINISH_DATE) = ThaiShortDate(DATA_EA2_D(COL_DATA_EA2_D.FINISH_DATE))
               End If
            
               mArray_DATA_EA2_D.Add DATA_EA2_D
            Next z
         Next k
      Next j
   Next i

   GetData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Set mArray = Nothing
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    Call mParam.Add(varItem, strName)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Sub ClearParam()
On Error GoTo ErrHandle
    Dim i As Integer
    For i = 1 To mParam.count
        mParam.Remove 1
    Next i
    Set mParam = Nothing
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CGrdArray)
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
End Property

Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   Set mExcel = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   
   If mVSP.SaveFile Then
      If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If
      
   If flagLastRec = True Then mVSP.CancelPrintFile = False
      
   Call PrintFooter
      
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings

Dim yy As Long
Dim XX As Long

   With mVSP
      strFontName = .FontName
      intFSize = .fontSize
      blnFBold = .fontBold
      blnFUnderLine = .FontUnderline
      tblBorder = .TableBorder
      
      .FontName = G_FONTNAMEBOTTOM
      .fontSize = 12 'G_FONTSIZEBOTTOM
      .fontBold = G_FONTBOLDBOTTOM

      yy = .currentY
      XX = .currentX
      .currentX = .MarginLeft
      .currentY = .PageHeight - .MarginBottom + 50
      .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
      .TextAlign = taLeftMiddle
      .Text = "รหัสรายงาน : " & SCREEN_ID
      .TextAlign = taCenterMiddle
      .Text = "กรมทางหลวง"
      .TextAlign = taRightMiddle
      .Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
      .currentX = XX
      .currentY = yy
      
      .FontName = strFontName
      .fontSize = intFSize
      .fontBold = blnFBold
      .FontUnderline = blnFUnderLine
      .TableBorder = tblBorder
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub



