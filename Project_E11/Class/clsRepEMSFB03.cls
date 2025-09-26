VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRepEMSFB03"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "clsRptEMSFB03"
Private Const SCREEN_ID As String = "EMSSB03"
Private Const TITLE_NAME As String = "รายละเอียดแสดงชนิดและจำนวนสิ่งของที่ต้องการประกาศสอบราคาซื้อ"
Private Const TITLE_NAME_S As String = "รายละเอียดแสดงชนิดและจำนวนสิ่งของที่ต้องการประกาศสอบราคาจ้าง"

Private Const PART_E_NAME As String = "เครื่องจักร"
Private Const PART_P_NAME As String = "ครุภัณฑ์สำนักงาน"

Private Const CONST_CONDITION_FORMAT As String = "<7|^78|<15" & VSP_NEW_LINE
Private Const CONST_ADJ_Y As Double = 100

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1

Private f101_service As clsF101_DAO
Private f101_data As clsF101_DTO

Private mCArray As CgrdArray

Private mF101_ID As String
Private mCol() As Long

Private mReportName As String
Private mCondition As String

Private curY As Long

Private Enum GRID_DATA
   COL_F101_ORDER_NO = 0
   COL_QUANTITY
   COL_UNIT_NAME
   COL_ORDER_DETAIL
   COL_QUOTATION_PRICE
   COL_TOTAL_QUOTATION_PRICE
   COL_COUNT
End Enum

Public Property Let SET_F101_ID(ByVal value As String)
   mF101_ID = value
End Property

Public Property Let SET_VSP(ByVal value As SVSP)
   Set mVSP = value
End Property

Public Property Get GET_VSP() As SVSP
   Set GET_VSP = mVSP
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set f101_service = New clsF101_DAO
   Set f101_data = New clsF101_DTO

   Set mCArray = New CgrdArray
   
   Call mCArray.init(GRID_DATA.COL_COUNT)
   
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
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Function RepEMSFB03() As Boolean
On Error GoTo ErrHandle
   
   RepEMSFB03 = False
   
   f101_data.SET_F101_ID = mF101_ID
   
   If Not f101_service.RepEMSFB03(f101_data) Then GoTo BEFORE_EXIT
   
   Set mCArray = f101_data.GET_CARRAY
   
   RepEMSFB03 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB03")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB03", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim sPrint As String
Dim sFormat As String

   With mVSP
      
'     Call PrintFooterGlobal(mvsp, SCREEN_ID)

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
   
   Dim part_header_name As String
   Dim top_header_name As String
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_S
            part_header_name = ""
            top_header_name = TITLE_NAME_S
            
      Case gAppType.App_Part_Type_E
         part_header_name = PART_E_NAME
         top_header_name = TITLE_NAME
              
      Case gAppType.App_Part_Type_P
         part_header_name = PART_P_NAME
         top_header_name = TITLE_NAME
         
   End Select
   
   Call PrintHeaderGlobal(mVSP, top_header_name & part_header_name, "", "", , , "<5|^90|>5" & VSP_NEW_LINE, , , , , False, False)
   Call PrintCondition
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

Private Sub PrintCondition()
On Error GoTo ErrHandle
   
   Dim fb As Boolean
   Dim fz As Long
   Dim tb As Long
   Dim pw As Long
   Dim ps As PenStyleSettings
   Dim Cy As Double
   Dim strprint As String
   Dim strformat As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      ps = .penStyle
      
      .TableBorder = tbNone
      .FontSize = G_FONTSIZEDETAIL + 2
      .FontBold = False
      
      .StartTable
         
         strprint = "|เลขที่|||วันที่|||พ.ศ.||"
         strformat = "<3|<6|<24|<2|<6|<24|<3|<6|<24|<2" & VSP_NEW_LINE
         Cy = .currentY
         .currentY = .currentY + 314
         Call .AddTable(strformat, "", strprint, mCol())
      
         .penStyle = psDot
         .currentY = .currentY - CONST_ADJ_Y
         
         Call DrawLineHorizonSpecial(mVSP, mCol(), strformat, 3, 3)
         Call DrawLineHorizonSpecial(mVSP, mCol(), strformat, 6, 6)
         Call DrawLineHorizonSpecial(mVSP, mCol(), strformat, 9, 10)
         
         .currentY = Cy
         
      .EndTable
      
      .penStyle = ps
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCondition")
   Err.Raise gErrhandler.LastErrNo, "PrintCondition", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim strprint As String
Dim strformat As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbAll
      .FontSize = 14
      .FontBold = False
   
      .StartTable
         
         strformat = "^6|^7|^9|^40|^7|^8|^11|^13" & VSP_NEW_LINE
         strprint = "ลำดับ|จำนวน|หน่วย |รายการ|ยี่ห้อ|ผลิตใน" & vbCrLf & "ประเทศ|ราคา|" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol())
         
         strprint = "|| ||||หน่วยละ|รวม" & VSP_NEW_LINE
         Call .AddTable(strformat, "", strprint, mCol())
         
         Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
         Call .TableCell(2, tcRowSpan, 1, 2, 2, 2)
         Call .TableCell(2, tcRowSpan, 1, 3, 2, 3)
         Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
         Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)
         Call .TableCell(2, tcRowSpan, 1, 6, 2, 6)
         
         Call .TableCell(2, tcColSpan, 1, 7, 1, 8)
         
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

Public Function ShowData() As Boolean
On Error GoTo ErrHandle
Dim RecordCount As Long

Dim strprint As String
Dim strformat As String

Dim i As Long

   With mVSP
      
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .TableBorder = tbAll
   
      If Not RepEMSFB03 Then GoTo BEFORE_EXIT
   
      RecordCount = mCArray.ItemCount
      
      .StartDoc
      
         For i = 1 To RecordCount
         
            strformat = "^6|>7|<9|<40|<7|<8|>11|>13" & VSP_NEW_LINE
            strprint = "" & mCArray(i, GRID_DATA.COL_F101_ORDER_NO) & _
                      "|" & Format_Number(mCArray(i, GRID_DATA.COL_QUANTITY), 0) & _
                      "|" & mCArray(i, GRID_DATA.COL_UNIT_NAME) & _
                      "|" & mCArray(i, GRID_DATA.COL_ORDER_DETAIL) & _
                      "|" & "" & _
                      "|" & "" & _
                      "|" & Format_Number(mCArray(i, GRID_DATA.COL_QUOTATION_PRICE)) & _
                      "|" & Format_Number(mCArray(i, GRID_DATA.COL_TOTAL_QUOTATION_PRICE))
            
            Call .AddTable_MAdj(strformat, strprint, mCol(), "0|0|0|0.9|0|0|0|0")
         Next i

      .EndDoc
   
   End With
   
'   Call PrintOverlayPageNo(mVSP, , 2150) 'Only for EMSFA08
   
   ShowData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function


