VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRepEMSFB05"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRptEMSFB05"
Private Const SCREEN_ID = "EMSSB11"
Private Const TITLE_NAME = "บันทึกรายการทำสัญญา"

Private Const HEADER_FORMAT_L1 As String = "^20|^60|<20" & VSP_NEW_LINE
Private Const HEADER_FORMAT_L2 As String = "^4|<9|<20|^3|^6|<58" & VSP_NEW_LINE
Private Const HEADER_FORMAT_L2_EX As String = "^4|<9|<38|^3|^6|<40" & VSP_NEW_LINE

Private Const REPORT_FORMAT_L1 As String = "^4|<3|^12|^3|^6|<72" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L2 As String = "^4|<8|<88" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L3 As String = "^4|<17|^52|^9|<18" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L3_2 As String = "^4|<17|^79" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L3_EX As String = "^4|<96" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L4 As String = "^4|<8|<30|^4|<54" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L5 As String = "^4|<21|^25|<6|<15|^6|^18|^5" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L5_2 As String = "^4|<21|^40|<6|<29" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L5_EX As String = "^4|<6|^18|<72" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L6 As String = "^4|<15|>18|^12|^10|^10|>18|^5|<8" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L7 As String = "^4|<18|^42|^6|^20|<10" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L8 As String = "^4|<25|^28|^7|^27|>9" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L8_2 As String = "^4|<5|^40|^6|^17|^5|^18|^5" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L9 As String = "^4|<12|^18|<66" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L9_2 As String = "^4|<3|"
Private Const REPORT_FORMAT_L10 As String = "^4|<15|^8|<73" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L11 As String = "^4|^3|<18|^18|<57" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L11_EX As String = "^4|^3|<15|<78" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L11_2 As String = "^4|^3|<14|^7|<72" & VSP_NEW_LINE
Private Const REPORT_FORMAT_L12_L13 As String = "^4|<14|^20|<62" & VSP_NEW_LINE

Private Const REPORT_FORMAT_END As String = "^50|>7|^30|<13" & VSP_NEW_LINE

Private Const ADJUST_SIZE As Integer = 2
Private Const ADJUST_UNDERLINE As Integer = 100

Private Const CHECKBOX_YES As String = "þ"
Private Const CHECKBOX_NO As String = "o"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1

Private f109_service As clsF109_DAO
Private f109_data As clsF109_DTO

Private mF109_ID As String
Private mCArray As CgrdArray
Private mCol() As Long

Public Property Let SET_F109_ID(value As String)
   mF109_ID = value
End Property

Public Property Let SET_VSP(ByVal value As SVSP)
   Set mVSP = value
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set f109_service = New clsF109_DAO
   Set f109_data = New clsF109_DTO
   
   Set mCArray = New CgrdArray
   
   Call mCArray.init(REPEMSFB05_DETAIL.COL_COUNT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Set f109_service = Nothing
   Set f109_data = Nothing
   
   Set mCArray = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Public Function Preview() As Boolean
On Error GoTo ErrHandle
   
   Preview = False
   
   If Not RepEMSFB05() Then GoTo BEFORE_EXIT
   If Not Operate Then GoTo BEFORE_EXIT

   Preview = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview")
   Err.Raise gErrhandler.LastErrNo, "Preview", gErrhandler.LastErrMsg
End Function

Private Function RepEMSFB05() As Boolean
On Error GoTo ErrHandle

   RepEMSFB05 = False
   
   f109_data.SET_F109_ID = mF109_ID
   
   If Not f109_service.RepEMSFB05(f109_data) Then GoTo BEFORE_EXIT
   
   Set mCArray = f109_data.GET_F109_ARRAY_D
   
   RepEMSFB05 = True
   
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
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      .StartDoc (True)
         
         Call PrintReport
         
      .EndDoc
   
   End With
   
   Operate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintReport()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim blnTypeS As Boolean
   Dim tmpData As String
   Dim printData As String
   Dim printFormat As String
   
   Dim calData() As String
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then blnTypeS = True
   
   With mVSP

      .TableBorder = tbNone

      printFormat = HEADER_FORMAT_L1
      
      .StartTable
         printData = "|" & TITLE_NAME & "|พ. 1-05" & VSP_NEW_LINE
         Call .AddTable(printFormat, "", printData, mCol)
         
         printData = "||กรมทางหลวง" & VSP_NEW_LINE
         Call .AddTable(printFormat, "", printData, mCol)
         
         printData = "||เริ่มใช้ 19 ธ.ค. 2545" & VSP_NEW_LINE
         Call .AddTable(printFormat, "", printData, mCol)
         
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2)
         Call .TableCell(G_FONTSIZETOP + ADJUST_SIZE, tcFontSize, 1, 2)
         Call .TableCell(3, tcRowSpan, 1, 2, 3, 2)
         Call .TableCell(taCenterMiddle, tcAlign, 1, 2)
      .EndTable
      
      printFormat = HEADER_FORMAT_L2
      
      Call CalText(mVSP, "^19|^81" & VSP_NEW_LINE, f109_data.GET_F109_NO, 1, calData)
      
      printData = "|สัญญาเลขที่|" & f109_data.GET_F109_NO & "||ลงวันที่|" & ThaiLongDate(f109_data.GET_F109_DATE) & VSP_NEW_LINE
      
      .StartTable
         If UBound(calData) > 0 Then
            printFormat = HEADER_FORMAT_L2_EX
         End If
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 6)
      .EndTable
      
      printFormat = REPORT_FORMAT_L1
      
      .StartTable
         printData = "1.|" & IIf(blnTypeS, CHECKBOX_YES, CHECKBOX_NO) & "| ผู้รับจ้าง  หรือ |" & IIf(blnTypeS, CHECKBOX_NO, CHECKBOX_YES) & "| ผู้ขาย|" & f109_data.GET_SUPPLIER_NAME & VSP_NEW_LINE
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell("Wingdings", tcFontName, 1, 2)
         Call .TableCell("Wingdings", tcFontName, 1, 4)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 6)
      .EndTable
      
      printFormat = REPORT_FORMAT_L2
      
      .StartTable
         printData = "2.|หน่วยงาน |" & f109_data.GET_ORG_NAME & VSP_NEW_LINE
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
      .EndTable
      
      printFormat = REPORT_FORMAT_L3
      
      Call CalText(mVSP, "^47|^53" & VSP_NEW_LINE, f109_data.GET_APPROVE_POS, 1, calData)
      
      If UBound(calData) > 0 Then
         printFormat = REPORT_FORMAT_L3_2
         
         Call CalText(mVSP, "^75|25" & VSP_NEW_LINE, f109_data.GET_APPROVE_POS, 1, calData)
         
         printData = "3.|ผู้มีอำนาจอนุมัติ รับราคา |" & calData(0) & VSP_NEW_LINE
         
         .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
         .EndTable
         
         If UBound(calData) > 0 Then
            tmpData = ""
            For i = 1 To UBound(calData)
               tmpData = tmpData & calData(i)
            Next
            
            printFormat = REPORT_FORMAT_L3_EX
            
            printData = "|" & tmpData & "  อนุมัติเมื่อ " & ThaiLongDate(f109_data.GET_APPROVE_DATE) & VSP_NEW_LINE
            
            .StartTable
               Call .AddTable_MAdj(printFormat, printData, mCol, "|0.95")
               Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2)
            .EndTable
         End If
      Else
         printData = "3.|ผู้มีอำนาจอนุมัติ รับราคา |" & calData(0) & _
                     "|  อนุมัติเมื่อ |" & ThaiLongDate(f109_data.GET_APPROVE_DATE) & VSP_NEW_LINE
         
         .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
            Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 5)
         .EndTable
      End If
      
      printFormat = REPORT_FORMAT_L4
      
      Call CalText(mVSP, "^50|^50" & VSP_NEW_LINE, f109_data.GET_BUY_DESCRIPTION, 1, calData)
      
      printData = "4.|" & IIf(blnTypeS, "จ้าง", "ซื้อ") & "โดยวิธี|" & f109_data.GET_PROCURE_METHOD & _
                  "|" & IIf(blnTypeS, "จ้าง", "ซื้อ") & "|" & calData(0) & VSP_NEW_LINE
      
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 5)
      .EndTable
      
      If UBound(calData) > 0 Then
         tmpData = ""
         For i = 1 To UBound(calData)
            tmpData = tmpData & calData(i)
         Next
         
         printData = "|" & tmpData & VSP_NEW_LINE
            
         .StartTable
            Call .AddTable_MAdj("^3|<97" & VSP_NEW_LINE, printData, mCol, "|0.95")
            Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2)
         .EndTable
      End If
      
      printData = "5.|ค่ารายงานนี้ถือจ่ายจากเงินตามประมาณการรายจ่ายเงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง ประจำปีงบประมาณ พ.ศ. " & f109_data.GET_EXP_BUDGET_YEAR & VSP_NEW_LINE
      Call .AddTable("^4|<96" & VSP_NEW_LINE, "", printData, mCol)
      
      printFormat = "^4|<15|<81" & VSP_NEW_LINE
      
      printData = "|ทางหลวงหมายเลข|" & f109_data.GET_HIGHWAY_NO & VSP_NEW_LINE
      
      .StartTable
         Call .AddTable_MAdj(printFormat, printData, mCol, "||0.95")
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
      .EndTable
      
      If f109_data.GET_HIGHWAY_NO = "" Then Call DrawLineDotColumn(printFormat, 3)
      
      printData = "|ชื่อทางสายหรือตอน|" & f109_data.GET_HIGHWAY_NAME & VSP_NEW_LINE
      
      .StartTable
         Call .AddTable_MAdj(printFormat, printData, mCol, "||0.95")
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
      .EndTable
      
      If f109_data.GET_HIGHWAY_NAME = "" Then Call DrawLineDotColumn(printFormat, 3)
      
      printFormat = "^4|<6|^18|<72" & VSP_NEW_LINE
      
      printData = "|จำนวน|" & IIf(f109_data.GET_HIGHWAY_AMT <> "", Format_Number(f109_data.GET_HIGHWAY_AMT), "") & "|บาท" & VSP_NEW_LINE
      
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
      .EndTable
      
      If f109_data.GET_HIGHWAY_AMT = "" Then Call DrawLineDotColumn(printFormat, 3)
      
      Call CalText(mVSP, "^23|^77" & VSP_NEW_LINE, IIf(f109_data.GET_APP_MONEY_NO <> "", f109_data.GET_APP_MONEY_NO, " "), 1, calData)
      
      If UBound(calData) > 0 Then
         printFormat = REPORT_FORMAT_L5_2
         
         printData = "|ได้รับอุนมัติเงินประจำงวดเลขที่|" & f109_data.GET_APP_MONEY_NO & _
                     "|ลงวันที่|" & ThaiLongDate(f109_data.GET_APP_MONEY_DATE) & VSP_NEW_LINE
         
         .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
            Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 5)
         .EndTable
         
         If f109_data.GET_APP_MONEY_NO = "" Then Call DrawLineDotColumn(printFormat, 3)
         If f109_data.GET_APP_MONEY_DATE = "" Then Call DrawLineDotColumn(printFormat, 5)
         
         printFormat = REPORT_FORMAT_L5_EX
         
         printData = "|จำนวน|" & IIf(f109_data.GET_APP_MONEY_AMT <> "", Format_Number(f109_data.GET_APP_MONEY_AMT), "") & "|บาท" & VSP_NEW_LINE
         
         .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
         .EndTable
         
         If f109_data.GET_APP_MONEY_AMT = "" Then Call DrawLineDotColumn(printFormat, 3)
      Else
         printFormat = REPORT_FORMAT_L5
         printData = "|ได้รับอุนมัติเงินประจำงวดเลขที่|" & f109_data.GET_APP_MONEY_NO & _
                     "|ลงวันที่|" & ThaiLongDate(f109_data.GET_APP_MONEY_DATE) & _
                     "|จำนวน|" & IIf(f109_data.GET_APP_MONEY_AMT <> "", Format_Number(f109_data.GET_APP_MONEY_AMT), "") & _
                     "|บาท" & VSP_NEW_LINE
         
         .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
            Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 5)
            Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 7)
         .EndTable
         
         If f109_data.GET_APP_MONEY_NO = "" Then Call DrawLineDotColumn(printFormat, 3)
         If f109_data.GET_APP_MONEY_DATE = "" Then Call DrawLineDotColumn(printFormat, 5)
         If f109_data.GET_APP_MONEY_AMT = "" Then Call DrawLineDotColumn(printFormat, 7)
      End If
      
      printFormat = REPORT_FORMAT_L6
      
      For i = 1 To mCArray.ItemCount
         printData = IIf(i = 1, "6.", "") & "|" & IIf(i = 1, "ราคาคิดเป็นเครื่องละ", "") & _
                     "|" & Format_Number(mCArray.data(i, REPEMSFB05_DETAIL.COL_PRICE)) & _
                     "|บาท  จำนวน|" & Format_Number(mCArray.data(i, REPEMSFB05_DETAIL.COL_QUANTITY), 0) & _
                     " ชุด|เป็นเงินทั้งสิ้น|" & Format_Number(mCArray.data(i, REPEMSFB05_DETAIL.COL_TOT_PRICE)) & "|บาท|" & VSP_NEW_LINE
      
         .StartTable
            Call .AddTable(printFormat, "", printData, mCol)
            Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
            Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 5)
            Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 7)
         .EndTable
      Next
      
      If mCArray.ItemCount = 0 Then
         printData = "6.|ราคาคิดเป็นเครื่องละ||บาท  จำนวน||เป็นเงินทั้งสิ้น||บาท|" & VSP_NEW_LINE
         Call .AddTable(printFormat, "", printData, mCol)
         Call DrawLineDotColumn(printFormat, 3, 5, 7)
      End If
      
      printFormat = REPORT_FORMAT_L7
      
      printData = "7.|เงินจัดสรรตามหนังสือเลขที่|" & f109_data.GET_ALLOCATE_DOC_NO & _
                  "|ลงวันที่|" & ThaiLongDate(f109_data.GET_ALLOCATE_DOC_DATE) & "|" & VSP_NEW_LINE
      
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 5)
      .EndTable
      
      If f109_data.GET_ALLOCATE_DOC_NO = "" Then Call DrawLineDotColumn(printFormat, 3)
      If f109_data.GET_ALLOCATE_DOC_DATE = "" Then Call DrawLineDotColumn(printFormat, 5)
      
      printFormat = REPORT_FORMAT_L8
      
      printData = "8.|อนุมัติให้ผูกพันงบประมาณข้ามปี พ.ศ.|" & f109_data.GET_COMPOUND_YEAR_FROM & _
                  "|ถึง พ.ศ.|" & f109_data.GET_COMPOUND_YEAR_TO & "|ตามหนังสือ" & VSP_NEW_LINE
      
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 5)
      .EndTable
      
      If f109_data.GET_COMPOUND_YEAR_FROM = "" Then Call DrawLineDotColumn(printFormat, 3)
      If f109_data.GET_COMPOUND_YEAR_TO = "" Then Call DrawLineDotColumn(printFormat, 5)
      
      printFormat = REPORT_FORMAT_L8_2
      
      printData = "|เลขที่|" & f109_data.GET_APPR_COMPOUND_NO & _
                  "|ลงวันที่|" & ThaiLongDate(f109_data.GET_APPR_COMPOUND_DATE) & _
                  "|วงเงิน|" & IIf(f109_data.GET_APPR_COMPOUND_AMT <> "", Format_Number(f109_data.GET_APPR_COMPOUND_AMT), "") & "|บาท" & VSP_NEW_LINE
                  
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 5)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 7)
      .EndTable
      
      If f109_data.GET_APPR_COMPOUND_NO = "" Then Call DrawLineDotColumn(printFormat, 3)
      If f109_data.GET_APPR_COMPOUND_DATE = "" Then Call DrawLineDotColumn(printFormat, 5)
      If f109_data.GET_APPR_COMPOUND_AMT = "" Then Call DrawLineDotColumn(printFormat, 7)
             
      printFormat = REPORT_FORMAT_L9
      
      printData = "9.|เงินประกันสัญญา|" & IIf(f109_data.GET_BAIL_AMT <> "", Format_Number(f109_data.GET_BAIL_AMT), "") & "|บาท   โดย" & VSP_NEW_LINE
                  
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
      .EndTable
             
      printFormat = REPORT_FORMAT_L9_2
      
      printData = "|" & IIf(f109_data.GET_BAIL_TYPE = gF109Bail.Cash, CHECKBOX_YES, CHECKBOX_NO) & _
                  "|เงินสด|" & IIf(f109_data.GET_BAIL_TYPE = gF109Bail.Cash, f109_data.GET_CASH_DESC, "") & VSP_NEW_LINE
                  
      .StartTable
         Call .AddTable_MAdj(printFormat & "<6|<87" & VSP_NEW_LINE, printData, mCol, "|||0.9")
         Call .TableCell("Wingdings", tcFontName, 1, 2)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 4)
      .EndTable
      
      If f109_data.GET_BAIL_TYPE <> gF109Bail.Cash Then Call DrawLineDotColumn(printFormat & "<6|<87" & VSP_NEW_LINE, 4)
      
      printData = "|" & IIf(f109_data.GET_BAIL_TYPE = gF109Bail.Cheque, CHECKBOX_YES, CHECKBOX_NO) & _
                  "|เช็คธนาคาร|" & IIf(f109_data.GET_BAIL_TYPE = gF109Bail.Cheque, f109_data.GET_CHEQUE_DESC, "") & VSP_NEW_LINE
                  
      .StartTable
         Call .AddTable_MAdj(printFormat & "<9|<84" & VSP_NEW_LINE, printData, mCol, "|||0.95")
         Call .TableCell("Wingdings", tcFontName, 1, 2)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 4)
      .EndTable
      
      If f109_data.GET_BAIL_TYPE <> gF109Bail.Cheque Then Call DrawLineDotColumn(printFormat & "<9|<84" & VSP_NEW_LINE, 4)
      
      printData = "|" & IIf(f109_data.GET_BAIL_TYPE = gF109Bail.Book, CHECKBOX_YES, CHECKBOX_NO) & _
                  "|หนังสือค้ำประกันธนาคาร|" & IIf(f109_data.GET_BAIL_TYPE = gF109Bail.Book, f109_data.GET_BAIL_BB_DESC, "") & VSP_NEW_LINE
                  
      .StartTable
         Call .AddTable_MAdj(printFormat & "<17|<76" & VSP_NEW_LINE, printData, mCol, "|||0.9")
         Call .TableCell("Wingdings", tcFontName, 1, 2)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 4)
      .EndTable
      
      If f109_data.GET_BAIL_TYPE <> gF109Bail.Book Then Call DrawLineDotColumn(printFormat & "<17|<76" & VSP_NEW_LINE, 4)
      
      printData = "|" & IIf(f109_data.GET_BAIL_TYPE = gF109Bail.Other, CHECKBOX_YES, CHECKBOX_NO) & _
                  "|อื่นๆ|" & IIf(f109_data.GET_BAIL_TYPE = gF109Bail.Other, f109_data.GET_BAIL_OTHER_DESC, "") & VSP_NEW_LINE
                  
      .StartTable
         Call .AddTable_MAdj(printFormat & "<5|<88" & VSP_NEW_LINE, printData, mCol, "|||0.9")
         Call .TableCell("Wingdings", tcFontName, 1, 2)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 4)
      .EndTable
      
      If f109_data.GET_BAIL_TYPE <> gF109Bail.Other Then Call DrawLineDotColumn(printFormat & "<5|<88" & VSP_NEW_LINE, 4)
      
      printFormat = REPORT_FORMAT_L10
      
      printData = "10.|เงินค่าประกันผลงาน|" & f109_data.GET_INSUR_PERCENT & "|%" & VSP_NEW_LINE
                  
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
      .EndTable
      
      If f109_data.GET_INSUR_PERCENT = "" Then Call DrawLineDotColumn(printFormat, 3)
      
      Dim blnHavePerday As Boolean
      Dim blnHaveDesc As Boolean
      Dim blnHavePercent As Boolean
      
      If f109_data.GET_FINE_PERDAY <> "" Then blnHavePerday = True
      If f109_data.GET_FINE_PERCENT <> "" Then blnHavePercent = True
      If f109_data.GET_FINE_DESC <> "" Then blnHaveDesc = True
      
      If blnHaveDesc Then
         printFormat = REPORT_FORMAT_L11_EX
         printData = "11.|" & CHECKBOX_YES & "|ค่าปรับผิดสัญญา" & IIf(True, "จ้าง", "ซื้อ") & _
                     "|" & f109_data.GET_FINE_DESC & VSP_NEW_LINE
      ElseIf blnHavePerday Then
         printFormat = REPORT_FORMAT_L11
         printData = "11.|" & CHECKBOX_YES & "|ค่าปรับผิดสัญญา" & IIf(True, "จ้าง", "ซื้อ") & "วันละ" & _
                     "|" & Format_Number(f109_data.GET_FINE_PERDAY) & "|บาท" & VSP_NEW_LINE

      Else
         printFormat = REPORT_FORMAT_L11
         printData = "11.|" & CHECKBOX_NO & "|ค่าปรับผิดสัญญา" & IIf(True, "จ้าง", "ซื้อ") & "วันละ" & "||%" & VSP_NEW_LINE
      End If
                 
      .StartTable
         If blnHaveDesc Then
            Call .AddTable_MAdj(printFormat, printData, mCol, "|||0.9")
         Else
            Call .AddTable(printFormat, "", printData, mCol)
         End If
         Call .TableCell("Wingdings", tcFontName, 1, 2)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 4)
      .EndTable
      
      If Not blnHavePerday And Not blnHaveDesc Then Call DrawLineDotColumn(printFormat, 4)
      
      printFormat = REPORT_FORMAT_L11_2
      printData = "|" & IIf(Not blnHavePerday And Not blnHaveDesc And blnHavePercent, CHECKBOX_YES, CHECKBOX_NO) & _
                  "|ค่าปรับผิดสัญญา" & IIf(False, "จ้าง|", "ซื้อ|") & f109_data.GET_FINE_PERCENT & _
                  "|% ต่อวัน  ของราคาสิ่งของที่ยังไม่ได้รับมอบ" & VSP_NEW_LINE
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell("Wingdings", tcFontName, 1, 2)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 4)
      .EndTable

      If Not blnHavePercent Then Call DrawLineDotColumn(printFormat, 4)
   
      printFormat = REPORT_FORMAT_L12_L13
      printData = "12.|วันเริ่มต้นสัญญาวันที่|" & ThaiLongDate(f109_data.GET_START_BARGAIN_DATE) & "|" & VSP_NEW_LINE
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
      .EndTable
      
      tmpData = ""
      If f109_data.GET_CONSIGN_PERIOD_TYPE = gExpectDate.Working Then
         tmpData = gExpectDate.WorkingName
      ElseIf f109_data.GET_CONSIGN_PERIOD_TYPE = gExpectDate.NonWorking Then
         tmpData = gExpectDate.NonWorkingName
      ElseIf f109_data.GET_CONSIGN_PERIOD_TYPE = "M" Then
         tmpData = "เดือน"
      End If
      
      If f109_data.GET_START_BARGAIN_DATE = "" Then Call DrawLineDotColumn(printFormat, 3)
      
      printData = "13.|วันสิ้นสุดสัญญาวันที่|" & ThaiLongDate(f109_data.GET_END_BARGAIN_DATE) & _
                  "|(ระยะเวลาดำเนินการ " & f109_data.GET_CONSIGN_PERIOD & " " & tmpData & ")" & VSP_NEW_LINE
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
      .EndTable
      
      If f109_data.GET_END_BARGAIN_DATE = "" Then Call DrawLineDotColumn(printFormat, 3)
      
      printFormat = REPORT_FORMAT_END
      
      printData = "|ลงชื่อ||ผู้บันทึก" & VSP_NEW_LINE
      Call .AddTable(printFormat, "", printData, mCol)
      Call DrawLineDotColumn(printFormat, 3)
      
      printData = "||(" & f109_data.GET_CREATE_NAME & ")|" & VSP_NEW_LINE
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
      .EndTable
      
      printData = "||" & f109_data.GET_CREATE_POS & "|" & VSP_NEW_LINE
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
      .EndTable
      
      printData = "|ลงวันที่|" & ThaiLongDate(f109_data.GET_F109_DATE) & "|" & VSP_NEW_LINE
      .StartTable
         Call .AddTable(printFormat, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 3)
      .EndTable
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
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


