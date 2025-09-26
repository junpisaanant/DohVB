VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRepEMSFB09"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRptEMSFB09"
Private Const SCREEN_ID = "EMSSB13"
Private Const TITLE_NAME = "แบบใบตรวจรับพัสดุ"

Private Const HEADER_FORMAT = "^20|^60|>20" & VSP_NEW_LINE
Private Const HEADER_FORMAT_L1 = "<4|<56|<35|^5" & VSP_NEW_LINE
Private Const HEADER_FORMAT_L2 = "<4|<91|^5" & VSP_NEW_LINE

Private Const HEADER_PART_FORMAT = "<100|" & VSP_NEW_LINE

Private Const EXAMINE_FORMAT_L1 = ">36|<13|^8|^4|<39" & VSP_NEW_LINE
Private Const EXAMINE_FORMAT_L2 = "<28|^12|^4|^5|^10|^4|^7|>28" & VSP_NEW_LINE
Private Const EXAMINE_FORMAT_L3 = ">33|^34|<33" & VSP_NEW_LINE
Private Const EXAMINE_FORMAT_L4 = ">45|^10|<45" & VSP_NEW_LINE
Private Const EXAMINE_FORMAT_L5 = ">10|^22|<16|^4|>10|^22|<16" & VSP_NEW_LINE
Private Const EXAMINE_FORMAT_L6 = ">10|<38|^4|>10|<38" & VSP_NEW_LINE

Private Const EXAMINE_FORMAT_L2_ADJ = "<25|^15|^5|^6|^12|^5|^7|>25" & VSP_NEW_LINE

Private Const OPERATOR_FORMAT_L1 = "^5|^35|^5|^55" & VSP_NEW_LINE
Private Const OPERATOR_FORMAT_L2 = "^40|^60" & VSP_NEW_LINE
Private Const OPERATOR_FORMAT_L3 = "^40|<40|^20" & VSP_NEW_LINE
Private Const OPERATOR_FORMAT_L4 = "^40|^10|>30|>20" & VSP_NEW_LINE
Private Const OPERATOR_FORMAT_L5 = "^40|^10|<40|>10" & VSP_NEW_LINE
Private Const OPERATOR_FORMAT_L5_EX = "^40|^10|<23|>8|^19" & VSP_NEW_LINE

Private Const OPERATOR_FORMAT_S = "<12|^5|<30|^5|<48" & VSP_NEW_LINE

Private Const OPERATOR_FORMAT_C1 = ">10|<30|^60" & VSP_NEW_LINE
Private Const OPERATOR_FORMAT_C2 = "<3|^5|^4|^5|^10|^5|^5|>3|^60" & VSP_NEW_LINE
Private Const OPERATOR_FORMAT_C2_ADJ = "<1|^5|^4|^6|^12|^5|^6|>1|^60" & VSP_NEW_LINE

Private Const CHECKBOX_YES As String = "þ"
Private Const CHECKBOX_NO As String = "o"

Private Const ADJUST_3_EXAMINE_SIZE As Integer = 2
Private Const ADJUST_UNDERLINE As Integer = 100

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1

Private f1281_service As clsF1281_DAO
Private f1281_data As clsF1281_DTO

Private blnCommit() As Boolean
Private blnAdjustSize As Boolean
Private blnPartTypeS As Boolean

Private mCArray As CgrdArray
Private mCol() As Long

Private mTextHeigth As Double
Private mTextHeigthEx As Double

Private mF128_1_ID As String

Private backUpFontName As String
Private backUpFontSize As Integer
Private backUpFontBold As Boolean
Private backUpTableBoarder As TableBorderSettings

Public Property Let SET_F128_1_ID(value As String)
   mF128_1_ID = value
End Property

Public Property Let SET_VSP(value As SVSP)
   Set mVSP = value
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set f1281_service = New clsF1281_DAO
   Set f1281_data = New clsF1281_DTO
   
   Set mCArray = New CgrdArray
   
   mCArray.init (REPEMSFB09_DETAIL.COL_COUNT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Set f1281_service = Nothing
   Set f1281_data = Nothing
   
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
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Public Function Preview() As Boolean
On Error GoTo ErrHandle
   
   Preview = False
   
   If Not RepEMSFB09() Then GoTo BEFORE_EXIT
   If Not Operate Then GoTo BEFORE_EXIT

   Preview = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview")
   Err.Raise gErrhandler.LastErrNo, "Preview", gErrhandler.LastErrMsg
End Function

Private Function RepEMSFB09() As Boolean
On Error GoTo ErrHandle

   RepEMSFB09 = False
   
   f1281_data.SET_F1281_ID = mF128_1_ID
   
   If Not f1281_service.RepEMSFB09(f1281_data) Then GoTo BEFORE_EXIT
   
   Set mCArray = f1281_data.GET_F1281_ARRAY_D
   
   If f1281_data.GET_PART_TYPE = gAppType.App_Part_Type_S Then
      blnPartTypeS = True
   End If
   
   Dim i As Integer
   Dim countCommit As Integer
   ReDim blnCommit(5) As Boolean
   
   If f1281_data.GET_COMMITTEE1_NAME <> "" Then blnCommit(0) = True
   If f1281_data.GET_COMMITTEE2_NAME <> "" Then blnCommit(1) = True
   If f1281_data.GET_COMMITTEE3_NAME <> "" Then blnCommit(2) = True
   If f1281_data.GET_COMMITTEE4_NAME <> "" Then blnCommit(3) = True
   If f1281_data.GET_COMMITTEE5_NAME <> "" Then blnCommit(4) = True
   
   countCommit = 0
   
   For i = 0 To UBound(blnCommit) - 1
      If blnCommit(i) Then countCommit = countCommit + 1
   Next
   
   If countCommit < 4 Then blnAdjustSize = True
   
   RepEMSFB09 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB09")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB09", gErrhandler.LastErrMsg
End Function

Private Function Operate() As Boolean
On Error GoTo ErrHandle

   Operate = False
   
   With mVSP
   
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = orPortrait
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = IIf(blnAdjustSize, G_FONTSIZEDETAIL + ADJUST_3_EXAMINE_SIZE, G_FONTSIZEDETAIL)
      .FontBold = G_FONTBOLDDETAIL
      
      .StartDoc (True)
         
         Call PrintReportHeader
         Call PrintPartExamine
         
         mTextHeigth = 0
         mTextHeigthEx = 0
         f1281_data.SET_EDIT_FLAG = FLAG_Y
         
         Call PrintPartOperator(True) 'Calculate Operator Part
         If Not CheckNotExceedPage(mVSP, mTextHeigth + mTextHeigthEx) Then
            f1281_data.SET_EDIT_FLAG = FLAG_N
            If Not CheckNotExceedPage(mVSP, mTextHeigth) Then
               Call .NewPage
            End If
         End If
         
         Call PrintPartOperator
         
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
   
   Dim i As Integer
   Dim tmpData As String
   Dim printData As String
   Dim printFormat As String
   
   Dim calData() As String
   
   Call BackUpProperty
   
   With mVSP

      .TableBorder = tbNone

      printFormat = HEADER_FORMAT
      
      .StartTable
         
         printData = "|" & TITLE_NAME & "|พ. 1-28/1" & VSP_NEW_LINE
         Call .AddTable(printFormat, "", printData, mCol)
         
         printData = "||กรมทางหลวง" & VSP_NEW_LINE
         Call .AddTable(printFormat, "", printData, mCol)
         
         printData = "||เริ่มใช้ 19 ธ.ค. 45" & VSP_NEW_LINE
         Call .AddTable(printFormat, "", printData, mCol)
         
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2)
         Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 2)
         Call .TableCell(G_FONTSIZEDETAIL, tcFontSize, 1, 3)
         Call .TableCell(G_FONTSIZEDETAIL, tcFontSize, 2, 3)
         Call .TableCell(G_FONTSIZEDETAIL, tcFontSize, 3, 3)
         Call .TableCell(3, tcRowSpan, 1, 2, 3, 2)
         Call .TableCell(taCenterMiddle, tcAlign, 1, 2)
   
      .EndTable
      
      printFormat = HEADER_FORMAT_L1
      
      printData = "1.|สัญญา/ใบสั่งซื้อ/ใบสั่งจ้างเลขที่  " & _
                  f1281_data.GET_REF_DOC_NO & "|ลงวันที่  " & _
                  ThaiLongDate(f1281_data.GET_REF_DOC_DATE) & "|" & VSP_NEW_LINE
      Call .AddTable(printFormat, "", printData, mCol)
      
      printFormat = HEADER_FORMAT_L2
      
      tmpData = IIf(blnPartTypeS, "จัดจ้าง", "จัดซื้อ") & " โดยวิธี  " & f1281_data.GET_PROCURE_METHOD_DESC & _
                "     ประเภท  " & IIf(f1281_data.GET_TYPE_DESC <> "", f1281_data.GET_TYPE_DESC, "-")
      
      Call CalText(mVSP, printFormat, tmpData, 2, calData)
      
      printData = "2.|" & calData(0) & "|" & VSP_NEW_LINE
      Call .AddTable(printFormat, "", printData, mCol)
      
      If UBound(calData) > 0 Then
         For i = 1 To UBound(calData)
            printData = "|" & calData(i) & "|" & VSP_NEW_LINE
            Call .AddTable(printFormat, "", printData, mCol)
         Next
      End If
      
      printData = "|ผู้ขาย/ผู้รับจ้าง  " & f1281_data.GET_SUPPLIER_NAME & "|" & VSP_NEW_LINE
      Call .AddTable_MAdj("<4|<91|^5" & VSP_NEW_LINE, printData, mCol, "|0.9|")
      
      Dim blnIsDtl As Boolean
      
      printData = "ใบเบิก"
      tmpData = "  -"
      
      For i = 1 To mCArray.ItemCount
         tmpData = IIf(i > 1, ",", "") & _
                   "  เลขที่ " & mCArray.data(i, REPEMSFB09_DETAIL.COL_F20_NO) & _
                   "  ลงวันที่ " & ThaiLongDate(mCArray.data(i, REPEMSFB09_DETAIL.COL_F20_DATE))
   
         Call CalText(mVSP, printFormat, printData & tmpData, 2, calData)
         
         If UBound(calData) > 0 Then
            printData = IIf(blnIsDtl, "|", "3.|") & printData & "|" & VSP_NEW_LINE
            blnIsDtl = True
            
            Call .AddTable(printFormat, "", printData, mCol)
            printData = "       " & tmpData
         Else
            printData = printData & tmpData
         End If
         
         tmpData = ""
      Next
      
      printData = IIf(blnIsDtl, "|", "3.|") & printData & tmpData & "|" & VSP_NEW_LINE
      Call .AddTable(printFormat, "", printData, mCol)
      
      printFormat = HEADER_FORMAT_L1
      
      printData = "4.|วันสิ้นสุดการส่งมอบพัสดุ/งาน   วันที่ " & ThaiLongDate(f1281_data.GET_EXPIRE_DATE) & "||" & VSP_NEW_LINE
      Call .AddTable(printFormat, "", printData, mCol)
      
      printFormat = IIf(blnAdjustSize, "<4|<21|<70|^5", "<4|<17|<74|^5") & VSP_NEW_LINE
      
      tmpData = IIf(f1281_data.GET_CONSIGN_LOC <> "", f1281_data.GET_CONSIGN_LOC, " ")
      
      Call CalText(mVSP, printFormat, tmpData, 3, calData)
      
      printData = "5.|ตรวจรับแล้วส่งพัสดุไปที่|" & calData(0) & "|" & VSP_NEW_LINE
      Call .AddTable_MAdj(printFormat, printData, mCol, "||0.9|")
      
      If UBound(calData) > 0 Then
         For i = 1 To UBound(calData)
            printData = "||" & calData(i) & "|" & VSP_NEW_LINE
            Call .AddTable_MAdj(printFormat, printData, mCol, "||0.9|")
         Next
      End If

   End With
   
   Call RollBackProperty
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReportHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintReportHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintPartExamine()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Dim tmpData As String
   Dim printData As String
   Dim printFormat As String
   
   Dim calData() As String
   
   Dim blnAdjust As Boolean
   Dim blnHaveData As Boolean

   Dim headerCurrentY As Double
   
   Call BackUpProperty

   With mVSP

      .TableBorder = tbNone
      
      printFormat = HEADER_PART_FORMAT
      
      printData = "ส่วนที่ 1. สำหรับคณะกรรมการตรวจรับพัสดุ|" & VSP_NEW_LINE
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 1)
         Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 1)
      .EndTable
      
      Call DrawLineHorizonSpecial(mVSP, mCol, printFormat, 1, 1)
      
      headerCurrentY = .currentY
      
      printData = " คณะกรรมการตรวจรับพัสดุได้ทำการตรวจรับพัสดุที่จัดซื้อ/จัดจ้างตามสัญญา/ใบสั่งซื้อ/ใบสั่งจ้างข้างต้นไว้ถูกต้องครบถ้วนแล้ว|" & VSP_NEW_LINE
      Call .AddTable(printFormat, "", printData, mCol)
      
      printFormat = EXAMINE_FORMAT_L1
      
      Dim blnHaveFine As Boolean
      
      If f1281_data.GET_FINE_FLAG = FLAG_Y Then
         blnHaveFine = True
      End If
      
      printData = IIf(blnHaveFine, CHECKBOX_YES, CHECKBOX_NO) & "|มีค่าปรับ||" & _
                  IIf(blnHaveFine, CHECKBOX_NO, CHECKBOX_YES) & "|ไม่มีค่าปรับ" & VSP_NEW_LINE
         
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell("Wingdings", tcFontName, 1, 1)
         Call .TableCell("Wingdings", tcFontName, 1, 4)
      .EndTable
      
      printFormat = IIf(blnAdjustSize, EXAMINE_FORMAT_L2_ADJ, EXAMINE_FORMAT_L2)
      
      blnHaveData = False
      
      tmpData = ThaiLongDate(f1281_data.GET_CONSIGNEE_DATE)
            
      If tmpData <> "" Then blnHaveData = True
            
      printData = "|ตรวจรับเมื่อวันที่|" & IIf(blnHaveData, Left$(tmpData, 2), "") & _
                  "|เดือน|" & IIf(blnHaveData, Mid$(tmpData, 3, IIf((Len(tmpData) - 6) > 0, Len(tmpData) - 6, 1)), "") & _
                  "|พ.ศ.|" & IIf(blnHaveData, Right$(tmpData, 4), "") & _
                  "|" & VSP_NEW_LINE
      Call .AddTable(printFormat, "", printData, mCol)
      
      Call DrawLineDotColumn(printFormat, 3, 5, 7)
      
      Call .FreeLine
      
      printFormat = EXAMINE_FORMAT_L3
      
      printData = "ลงนาม||" & f1281_data.GET_COMMITTEE1_RES & VSP_NEW_LINE
      Call .AddTable(printFormat, "", printData, mCol)
      
      Call DrawLineDotColumn(printFormat, 2)
      
      printFormat = EXAMINE_FORMAT_L4
      
      tmpData = "( " & f1281_data.GET_COMMITTEE1_NAME & " )"
      
      Call CalText(mVSP, printFormat, tmpData, 1, calData)
      
      blnAdjust = False
      
      If UBound(calData) > 0 Then
         blnAdjust = True
      End If
      
      tmpData = f1281_data.GET_COMMITTEE1_POS
      
      Call CalText(mVSP, printFormat, tmpData, 3, calData)
   
      If UBound(calData) > 0 Then
         blnAdjust = True
      End If
      
      If Not blnAdjust Then
         printData = "( " & f1281_data.GET_COMMITTEE1_NAME & _
                     " )|ตำแหน่ง|" & f1281_data.GET_COMMITTEE1_POS & VSP_NEW_LINE
         
         Call .AddTable(printFormat, "", printData, mCol)
      Else
         printData = "( " & f1281_data.GET_COMMITTEE1_NAME & " )|" & VSP_NEW_LINE
         Call .AddTable("^100|" & VSP_NEW_LINE, "", printData, mCol)
         
         printData = "ตำแหน่ง  " & f1281_data.GET_COMMITTEE1_POS & "|" & VSP_NEW_LINE
         Call .AddTable_MAdj("^100|" & VSP_NEW_LINE, printData, mCol, "0.9|")
      End If
      
      Call .FreeLine
      
      printFormat = EXAMINE_FORMAT_L5
      
      printData = "  ลงนาม||" & IIf(blnCommit(1), f1281_data.GET_COMMITTEE2_RES, "กรรมการตรวจรับ") & "||" & _
                  "  ลงนาม||" & IIf(blnCommit(2), f1281_data.GET_COMMITTEE3_RES, "กรรมการตรวจรับ") & VSP_NEW_LINE
      Call .AddTable(printFormat, "", printData, mCol)
      
      Call DrawLineDotColumn(printFormat, 2, 6)
      
      If blnCommit(1) Then
         printData = "( " & f1281_data.GET_COMMITTEE2_NAME & " )||"
         
         If blnCommit(2) Then
            printData = printData & "( " & f1281_data.GET_COMMITTEE3_NAME & " )"
            Call .AddTable_MAdj("^48|^4|^48" & VSP_NEW_LINE, printData, mCol, "0.9||0.9")
         Else
            printData = printData & "(||)"
            Call .AddTable_MAdj("^48|^4|>10|^22|<16" & VSP_NEW_LINE, printData, mCol, "0.9||||")
            
            Call DrawLineDotColumn(printFormat, 4)
         End If
      Else
         printData = "(||)||"
         
         If blnCommit(2) Then
            printData = printData & "( " & f1281_data.GET_COMMITTEE3_NAME & " )"
            Call .AddTable_MAdj(">10|^22|<16|^4|^48" & VSP_NEW_LINE, printData, mCol, "||||0.9")
            
            Call DrawLineDotColumn(printFormat, 2)
         Else
            printData = printData & "(||)"
            Call .AddTable(printFormat, "", printData, mCol)
            
            Call DrawLineDotColumn(printFormat, 2, 6)
         End If
      End If
      
      printFormat = EXAMINE_FORMAT_L6
      
      printData = "ตำแหน่ง|" & IIf(blnCommit(1), f1281_data.GET_COMMITTEE2_POS, "") & "||" & _
                  "ตำแหน่ง|" & IIf(blnCommit(2), f1281_data.GET_COMMITTEE3_POS, "") & VSP_NEW_LINE
      Call .AddTable_MAdj(printFormat, printData, mCol, "|0.9|||0.9")
      
      If Not blnCommit(1) Then Call DrawLineDotColumn(EXAMINE_FORMAT_L5, 2)
      If Not blnCommit(2) Then Call DrawLineDotColumn(EXAMINE_FORMAT_L5, 6)
      
      Call .FreeLine
      
      If blnCommit(3) Or blnCommit(4) Then
         printFormat = EXAMINE_FORMAT_L5
      
         printData = "  ลงนาม||" & IIf(blnCommit(3), f1281_data.GET_COMMITTEE2_RES, "กรรมการตรวจรับ") & "||" & _
                     "  ลงนาม||" & IIf(blnCommit(4), f1281_data.GET_COMMITTEE3_RES, "กรรมการตรวจรับ") & VSP_NEW_LINE
         Call .AddTable(printFormat, "", printData, mCol)
         
         Call DrawLineDotColumn(printFormat, 2, 6)
            
         If blnCommit(3) Then
            printData = "( " & f1281_data.GET_COMMITTEE4_NAME & " )||"
            
            If blnCommit(4) Then
               printData = printData & "( " & f1281_data.GET_COMMITTEE5_NAME & " )"
               Call .AddTable_MAdj("^48|^4|^48" & VSP_NEW_LINE, printData, mCol, "0.9||0.9")
            Else
               printData = printData & "(||)"
               Call .AddTable_MAdj("^48|^4|>10|^24|<16" & VSP_NEW_LINE, printData, mCol, "0.9||||")
               
               Call DrawLineDotColumn(printFormat, 4)
            End If
         Else
            printData = "(||)||"
            
            If blnCommit(4) Then
               printData = printData & "( " & f1281_data.GET_COMMITTEE5_NAME & " )"
               Call .AddTable_MAdj(">10|^22|<16|^4|^48" & VSP_NEW_LINE, printData, mCol, "||||0.9")
               
               Call DrawLineDotColumn(printFormat, 2)
            Else
               printData = printData & "(||)"
               Call .AddTable(printFormat, "", printData, mCol)
               
               Call DrawLineDotColumn(printFormat, 2, 6)
            End If
         End If
   
         printFormat = EXAMINE_FORMAT_L6
      
         printData = "ตำแหน่ง|" & IIf(blnCommit(3), f1281_data.GET_COMMITTEE4_POS, "") & "||" & _
                     "ตำแหน่ง|" & IIf(blnCommit(4), f1281_data.GET_COMMITTEE5_POS, "") & VSP_NEW_LINE
         Call .AddTable_MAdj(printFormat, printData, mCol, "|0.9|||0.9")
         
         If Not blnCommit(3) Then Call DrawLineDotColumn(EXAMINE_FORMAT_L5, 2)
         If Not blnCommit(4) Then Call DrawLineDotColumn(EXAMINE_FORMAT_L5, 6)
         
         Call .FreeLine
      End If

'End Part
      
      Call .DrawLine(.MarginLeft, headerCurrentY, .MarginLeft, .currentY)
      Call .DrawLine(.PageWidth - .MarginRight, headerCurrentY, .PageWidth - .MarginRight, .currentY)
      
      printFormat = HEADER_PART_FORMAT
      
      Call DrawLineHorizonSpecial(mVSP, mCol, printFormat, 1, 1)
      
   End With
   
   Call RollBackProperty
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintExamine")
   Err.Raise gErrhandler.LastErrNo, "PrintExamine", gErrhandler.LastErrMsg
End Sub

Private Sub PrintPartOperator(Optional ByVal notPrint As Boolean = False)
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim tmpData As String
   Dim printData As String
   Dim printFormat As String
   Dim codeLineFormat As String
   
   Dim calDataCount As Integer
   Dim calDataCode() As String
   Dim calDataName() As String
   
   Dim tmpCode As String
   Dim tmpName As String
   
   Dim blnNoCode As Boolean
   Dim blnNoName As Boolean
   Dim blnHaveData As Boolean
   Dim blnHaveDataEx As Boolean
   
   Dim amountCurrentY As Double
   Dim consignCurrentY As Double
   Dim headerCurrentY As Double
   Dim tmpCurrentY As Double
   
   Dim consignTextHei As Double
   
   Call BackUpProperty
   
   With mVSP
      
      codeLineFormat = "^40|^40|^2|^16|^2" & VSP_NEW_LINE
      
      printFormat = HEADER_PART_FORMAT
      
      printData = " |" & VSP_NEW_LINE
      
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigthEx)
      Else
         If f1281_data.GET_EDIT_FLAG = FLAG_Y Then
            .FreeLine
         End If
      End If

      printData = "ส่วนที่ 2. สำหรับเจ้าหน้าที่พัสดุ|" & VSP_NEW_LINE
      
      .FontBold = G_FONTBOLDTOP
      .FontSize = G_FONTSIZETOP
      
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
      End If
       
      Call RollBackProperty
      Call BackUpProperty
       
      .TableBorder = tbAll

      printFormat = OPERATOR_FORMAT_L1
      
      printData = "ก.|สำหรับเจ้าหน้าที่หน่วยงานผู้รับพัสดุ|ข.|สำหรับเจ้าหน้าที่หน่วยงานผู้ทำสัญญา" & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
         Call DrawLineHorizonSpecial(mVSP, mCol, printFormat, 1, 4)
      End If
      
      .TableBorder = tbColumns
      
      headerCurrentY = .currentY
      
      printFormat = OPERATOR_FORMAT_L2
      
      printData = "|ปีงบประมาณ " & f1281_data.GET_BUDGET_YEAR & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
         Call DrawLineHorizonSpecial(mVSP, mCol, printFormat, 2, 2)
      End If
      
      printFormat = OPERATOR_FORMAT_L3
      
      printData = "ข้าพเจ้าได้รับพัสดุ/งานจ้างที่คณะกรรมการ |รายการ|รหัส" & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(taCenterMiddle, tcColAlign, 1, 2)
            Call .TableCell(taCenterMiddle, tcColAlign, 1, 3)
            Call DrawLineHorizonSpecial(mVSP, mCol, printFormat, 2, 3)
         .EndTable
      End If
      
      blnHaveData = False
      blnHaveDataEx = False
      
      If f1281_data.GET_PLAN_NAME <> "" Then
         blnHaveData = True
      End If
      
      If f1281_data.GET_PLAN_CODE <> "" Then
         blnHaveDataEx = True
      End If
      
      Call CalText(mVSP, printFormat, "แผนงาน " & f1281_data.GET_PLAN_NAME, 2, calDataName)
      
      If Not blnHaveDataEx Then f1281_data.SET_PLAN_CODE = " "
      Call CalText(mVSP, printFormat, f1281_data.GET_PLAN_CODE, 3, calDataCode)
      
      printData = "ตรวจรับพัสดุตามส่วนที่ 1 ไว้ถูกต้องครบถ้วนแล้ว |" & calDataName(0) & "|" & calDataCode(0) & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
         If Not blnHaveData Then Call DrawLineDotColumn("^40|^10|^28|^22" & VSP_NEW_LINE, 3)
         If Not blnHaveDataEx Then Call DrawLineDotColumn(codeLineFormat, 4)
      End If
      
      blnNoCode = False
      blnNoName = False
      
      If UBound(calDataCode) > 0 Or UBound(calDataName) > 0 Then
         calDataCount = IIf(UBound(calDataCode) > UBound(calDataName), UBound(calDataCode), UBound(calDataName))
         
         For i = 1 To calDataCount
            If i > UBound(calDataCode) Then blnNoCode = True
            If i > UBound(calDataName) Then blnNoName = True
            
            If Not blnNoCode Then
               tmpCode = calDataCode(i)
            Else
               tmpCode = ""
            End If
            
            If Not blnNoName Then
               tmpName = calDataName(i)
            Else
               tmpName = ""
            End If
            
            printData = "|" & tmpName & "|" & tmpCode & VSP_NEW_LINE
            If notPrint Then
               Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
            Else
               Call .AddTable(printFormat, "", printData, mCol)
            End If
         Next
      End If
      
      blnHaveData = False
      
      If f1281_data.GET_FUND_CODE <> "" Then
         blnHaveData = True
      End If
      
      If Not blnHaveData Then f1281_data.SET_FUND_CODE = " "
      Call CalText(mVSP, printFormat, f1281_data.GET_FUND_CODE, 3, calDataCode)
      
      printData = "|รหัสศูนย์ต้นทุน|" & calDataCode(0) & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
         If Not blnHaveData Then Call DrawLineDotColumn(codeLineFormat, 3)
      End If
      
      If UBound(calDataCode) > 0 Then
         For i = 1 To UBound(calDataCode)
            printData = "||" & calDataCode(i) & VSP_NEW_LINE
            If notPrint Then
               Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
            Else
               Call .AddTable(printFormat, "", printData, mCol)
               If Not blnHaveData Then Call DrawLineDotColumn(codeLineFormat, 3)
            End If
         Next
      End If
      
      blnHaveData = False
      
      If f1281_data.GET_MONEY_CODE <> "" Then
         blnHaveData = True
      End If
      
      If Not blnHaveData Then f1281_data.SET_MONEY_CODE = " "
      Call CalText(mVSP, printFormat, f1281_data.GET_MONEY_CODE, 3, calDataCode)
      
      printData = "|รหัสแหล่งของเงิน|" & calDataCode(0) & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
         If Not blnHaveData Then Call DrawLineDotColumn(codeLineFormat, 3)
      End If
      
      If UBound(calDataCode) > 0 Then
         For i = 1 To UBound(calDataCode)
            printData = "||" & calDataCode(i) & VSP_NEW_LINE
            If notPrint Then
               Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
            Else
               Call .AddTable(printFormat, "", printData, mCol)
               If Not blnHaveData Then Call DrawLineDotColumn(codeLineFormat, 3)
            End If
         Next
      End If
      
      consignCurrentY = .currentY
      
      printData = "|รายการผูกพันงบประมาณ|" & VSP_NEW_LINE
      If notPrint Then
         consignTextHei = mTextHeigth
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
      End If
      
      blnHaveData = False
      blnHaveDataEx = False
      
      If f1281_data.GET_ACT_NAME <> "" Then
         blnHaveData = True
      End If
      
      f1281_data.SET_ACT_CODE = Replace(f1281_data.GET_ACT_CODE, " ", "")
      
      If f1281_data.GET_ACT_CODE <> "" Then
         blnHaveDataEx = True
      End If
      
      Call CalText(mVSP, printFormat, "รหัสกิจกรรมหลัก " & f1281_data.GET_ACT_NAME, 2, calDataName)
      
      If Not blnHaveDataEx Then f1281_data.SET_ACT_CODE = " "
      Call CalText(mVSP, printFormat, f1281_data.GET_ACT_CODE, 3, calDataCode)

      printData = "|" & calDataName(0) & "|" & calDataCode(0) & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
         If Not blnHaveData Then Call DrawLineDotColumn("^40|^17|^21|^2|^20" & VSP_NEW_LINE, 3)
         If Not blnHaveDataEx Then Call DrawLineDotColumn(codeLineFormat, 3)
      End If

      blnNoCode = False
      blnNoName = False

      If UBound(calDataCode) > 0 Or UBound(calDataName) > 0 Then
         calDataCount = IIf(UBound(calDataCode) > UBound(calDataName), UBound(calDataCode), UBound(calDataName))

         For i = 1 To calDataCount
            If i > UBound(calDataCode) Then blnNoCode = True
            If i > UBound(calDataName) Then blnNoName = True

            If Not blnNoCode Then
               tmpCode = calDataCode(i)
            Else
               tmpCode = ""
            End If

            If Not blnNoName Then
               tmpName = calDataName(i)
            Else
               tmpName = ""
            End If

            printData = "|" & tmpName & "|" & tmpCode & VSP_NEW_LINE
            If notPrint Then
               Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
            Else
               Call .AddTable(printFormat, "", printData, mCol)
            End If
         Next
      End If
      
      blnHaveData = False
      blnHaveDataEx = False
      
      If f1281_data.GET_BUDGET_NAME <> "" Then
         blnHaveData = True
      End If
      
      If f1281_data.GET_BUDGET_CODE <> "" Then
         blnHaveDataEx = True
      End If

      Call CalText(mVSP, printFormat, "รหัสงบประมาณ " & f1281_data.GET_BUDGET_NAME, 2, calDataName)
      
      If Not blnHaveDataEx Then f1281_data.SET_BUDGET_CODE = " "
      Call CalText(mVSP, printFormat, f1281_data.GET_BUDGET_CODE, 1, calDataCode)

      printData = "|" & calDataName(0) & "|" & calDataCode(0) & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
         If Not blnHaveData Then Call DrawLineDotColumn("^40|^15|^23|^22" & VSP_NEW_LINE, 3)
         If Not blnHaveDataEx Then Call DrawLineDotColumn(codeLineFormat, 3)
      End If

      blnNoCode = False
      blnNoName = False

      If UBound(calDataCode) > 0 Or UBound(calDataName) > 0 Then
         calDataCount = IIf(UBound(calDataCode) > UBound(calDataName), UBound(calDataCode), UBound(calDataName))

         For i = 1 To calDataCount
            If i > UBound(calDataCode) Then blnNoCode = True
            If i > UBound(calDataName) Then blnNoName = True

            If Not blnNoCode Then
               tmpCode = calDataCode(i)
            Else
               tmpCode = ""
            End If

            If Not blnNoName Then
               tmpName = calDataName(i)
            Else
               tmpName = ""
            End If

            printData = "|" & tmpName & "|" & tmpCode & VSP_NEW_LINE
            If notPrint Then
               Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
            Else
               Call .AddTable(printFormat, "", printData, mCol)
            End If
         Next
      End If
      
      blnHaveData = False
      If f1281_data.GET_FUND_RESERVE_NO <> "" Then
         blnHaveData = True
      End If
      
      If Not blnHaveData Then f1281_data.SET_FUND_RESERVE_NO = " "
      Call CalText(mVSP, "^19|^92" & VSP_NEW_LINE, f1281_data.GET_FUND_RESERVE_NO, 1, calDataCode)
      
      printData = "|เลขที่เอกสารสำรองเงิน|" & calDataCode(0) & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
         If Not blnHaveData Then Call DrawLineDotColumn(codeLineFormat, 3)
      End If
      
      If UBound(calDataCode) > 0 Then
         For i = 1 To UBound(calDataCode)
            printData = "||" & calDataCode(i) & VSP_NEW_LINE
            If notPrint Then
               Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
            Else
               Call .AddTable(printFormat, "", printData, mCol)
            End If
         Next
      End If
      
      printData = "||" & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
         Call DrawLineHorizonSpecial(mVSP, mCol, printFormat, 2, 3)
      End If
      
      printFormat = OPERATOR_FORMAT_L2
      
      .TableBorder = tbNone
      
      amountCurrentY = .currentY
      
      printFormat = OPERATOR_FORMAT_L4
      
      printData = "|จำนวนเงิน|" & Format_Number(f1281_data.GET_AMOUNT, , , True) & " -|บาท" & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
      End If
      
      blnHaveData = False
      
      If f1281_data.GET_GF_DATE <> "" Then blnHaveData = True
      
      printFormat = OPERATOR_FORMAT_L5_EX
      
      printData = "|เลขที่ GF|" & f1281_data.GET_GF_NO & "|ลงวันที่|" & _
                  IIf(blnHaveData, ThaiLongDate(f1281_data.GET_GF_DATE), "") & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
         Call DrawLineDotColumn("^40|^10|<23|>8|^1|<17|^1" & VSP_NEW_LINE, 3, 6)
      End If
      
      printFormat = OPERATOR_FORMAT_L5
      
      printData = "|เลขที่ PO|" & f1281_data.GET_PO_NO & "|" & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
         Call DrawLineDotColumn(printFormat, 3)
      End If
      
      tmpCurrentY = .currentY
      
'End Part
      
      .currentY = consignCurrentY
      printFormat = OPERATOR_FORMAT_C1
      
      printData = "(ลงนาม)||" & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, consignTextHei)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
         Call DrawLineDotColumn(">10|<28|^62|" & VSP_NEW_LINE, 2)
      End If
      
      blnHaveData = False
      
      If f1281_data.GET_CONSIGNEE_NAME <> "" Then blnHaveData = True
      
      If blnHaveData Then
         printData = "( " & f1281_data.GET_CONSIGNEE_NAME & " )|" & VSP_NEW_LINE
         If notPrint Then
            Call CalTable(mVSP, mCol, "^40|^60" & VSP_NEW_LINE, printData, consignTextHei, "0.9|")
         Else
            Call .AddTable_MAdj("^40|^60" & VSP_NEW_LINE, printData, mCol, "0.9|")
         End If
      Else
         printData = "(||)|" & VSP_NEW_LINE
         If notPrint Then
            Call CalTable(mVSP, mCol, ">10|^28|<2|^60" & VSP_NEW_LINE, printData, consignTextHei)
         Else
            Call .AddTable(">10|^28|<2|^60" & VSP_NEW_LINE, "", printData, mCol)
            Call DrawLineDotColumn(">10|<28|^62|" & VSP_NEW_LINE, 2)
         End If
      End If
      
      printData = "ตำแหน่ง|" & f1281_data.GET_CONSIGNEE_POS & "|" & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, consignTextHei, "|0.9|")
      Else
         Call .AddTable_MAdj(printFormat, printData, mCol, "|0.9|")
         If Not blnHaveData Then Call DrawLineDotColumn(">10|<28|^62|" & VSP_NEW_LINE, 2)
      End If
      
      printFormat = IIf(blnAdjustSize, OPERATOR_FORMAT_C2_ADJ, OPERATOR_FORMAT_C2)
      
      blnHaveData = False
   
      tmpData = ThaiLongDate(f1281_data.GET_CONSIGNEE_DATE)
            
      If tmpData <> "" Then blnHaveData = True
            
      printData = "|วันที่|" & IIf(blnHaveData, Left$(tmpData, 2), "") & _
                  "|เดือน|" & IIf(blnHaveData, Mid$(tmpData, 3, IIf((Len(tmpData) - 6) > 0, Len(tmpData) - 6, 1)), "") & _
                  "|พ.ศ.|" & IIf(blnHaveData, Right$(tmpData, 4), "") & _
                  "||" & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, consignTextHei)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
         Call DrawLineDotColumn(printFormat, 3, 5, 7)
      End If
      
      If .currentY < tmpCurrentY Then
         .currentY = tmpCurrentY
      End If
      
      If Not notPrint Then
         printFormat = OPERATOR_FORMAT_L5

         Call DrawLineVerticalSpecial(mVSP, mCol, printFormat, 2, amountCurrentY, .currentY)

         Call .DrawLine(.MarginLeft, headerCurrentY, .MarginLeft, .currentY)
         Call .DrawLine(.PageWidth - .MarginRight, headerCurrentY, .PageWidth - .MarginRight, .currentY)

         printFormat = HEADER_PART_FORMAT

         Call DrawLineHorizonSpecial(mVSP, mCol, printFormat, 1, 1)
      End If

      printFormat = OPERATOR_FORMAT_S

      printData = "จัดทำ 4 ฉบับ|" & _
                  "|ฉบับที่ 1  หน่วยงานผู้เบิก - จ่ายเงิน|" & _
                  "|ฉบับที่ 2  หน่วยงานพัสดุไว้ลงบัญชีวัสดุ / ทะเบียนครุภัณฑ์" & VSP_NEW_LINE
      If notPrint Then
         If consignTextHei > mTextHeigth Then
            mTextHeigth = consignTextHei
         End If
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
      End If

      printData = "|" & _
                  "|ฉบับที่ 3  ผู้ขาย / ผู้รับจ้าง|" & _
                  "|ฉบับที่ 4  เก็บไว้ต้นฉบับสัญญา" & VSP_NEW_LINE
      If notPrint Then
         Call CalTable(mVSP, mCol, printFormat, printData, mTextHeigth)
      Else
         Call .AddTable(printFormat, "", printData, mCol)
      End If
      
   End With

   Call RollBackProperty

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintPartOperator")
   Err.Raise gErrhandler.LastErrNo, "PrintPartOperator", gErrhandler.LastErrMsg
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
