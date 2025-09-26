VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSF818"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSF818"
Private Const SCREEN_ID As String = "EMSF818"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private mCArray As CgrdArray
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private mTotal_CONST_QUANTITY As Double
Private mTotal_CONST_PRICE As Double
Private mTotal_CONST_CURRENT_PRICE As Double
Private mTotal_CONST_LAST_SALES_PRICE As Double

Private Const CONST_FORMAT_HEADER_REPORT = "<20|^20|>60" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_COMMITTE_REPORT = ">35|^25|<35" & VSP_NEW_LINE
Private Const CONST_FORMAT_COMMITTE_REPORT_POS = ">35|<60" & VSP_NEW_LINE
Private Const CONST_FORMAT_DOC_DATE_REPORT = "^20|>20|>60" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE = "^230|^600|^650|^350|^400|^500|^400|^470|^440" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = "^!0|^230|<600|<650|>350|<400|>500|>400|>470|<!440" & VSP_NEW_LINE
Private Const CONST_FORMAT_TOTAL_TABLE = "^230|<600|^650|>350|<400|>500|>400|>470|^440" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 16
Private Const CONST_NO = 0  ' ลำดับ
Private Const CONST_MAKE_CODE = 1 '  ยี่ห้อ
Private Const CONST_MAKE_NAME = 2 '  ชื่อยี่ห้อ
Private Const CONST_PART_CODE = 3 '  หมายเลขพัสดุ
Private Const CONST_PART_NAME = 4 '  ชื่อพัสดุ
Private Const CONST_QUANTITY = 5 'จำนวน
Private Const CONST_UNIT_NAME = 6
Private Const CONST_PRICE = 7 'ราคาซื้อ
Private Const CONST_CURRENT_PRICE = 8 'ราคาปัจจุบัน
Private Const CONST_LAST_SALES_PRICE = 9 'ราคาขายทอดตลาดครั้งสุดท้าย
Private Const CONST_FLAG_DISPOSAL_NAME = 10 'FLAG ควรจำหน่ายY : ควรจำหน่ายN : ควรระงับ
Private Const CONST_OPINION_REMARK = 11 'หมายเหตุ
Private Const CONST_JN5_D_ID = 12 'ID ของรายละเอียด จน.1
Private Const CONST_PART_ID = 13 'ID พัสดุอื่นๆ
Private Const CONST_FLAG_DISPOSAL = 14 'FLAG ควรจำหน่ายY : ควรจำหน่ายN : ควรระงับ
Private Const CONST_FLAG_APPROVE = 15 'FLAG อนุมัติ

Private mExcel As Object
Private mLastYofHeader As Double
Private mLastYofData As Double
Private Const CONST_HEIGHT_COMMITEE = 5000 'For font 14

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set mPara = New Collection
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

If Not mPara Is Nothing Then Set mPara = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
    Call mPara.Add(Item, Key)
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
    Set mCArray = RHS
    Call mCArray.init(CONST_COL_COUNT)
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle

Dim i As Long
For i = 1 To mPara.count
    mPara.Remove i
Next
Set mPara = Nothing
Set mPara = New Collection

BEFORE_EXIT:
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub
Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean

End Function
Public Function ExcelPrint(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function
Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   
If mVSP Is Nothing Then GoTo BEFORE_EXIT
clsReport_Previews = preview_report(ErrCode)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function
Private Function clsReport_Prints(ErrCode As Long) As Boolean

End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
   Set mVSP = RHS
End Property
Private Sub SET_FormatPage()
On Error GoTo ErrHandle

With mVSP

    .MarginTop = G_MARGINTOP
    .MarginBottom = G_MARGINBOTTOM
    .MarginLeft = G_MARGINLEFT
    .MarginRight = G_MARGINRIGHT
    .PaperSize = pprA4
    .Orientation = orPortrait
    .TableBorder = tbNone
    
End With
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SET_FormatPage")
    Err.Raise gErrhandler.LastErrNo, "SET_FormatPage", gErrhandler.LastErrMsg
End Sub

Private Function preview_report(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim k As Long
Dim l As Long
Dim StartY As Long
Dim blnCommitteePrinted As Boolean

   Call SET_FormatPage
   
   With mVSP
   
      .TableSep = VSP_TABLE_SEP
      .newlineSymbol = VSP_NEW_LINE
      .StartDoc
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbColumns
      
   
      For i = 1 To mCArray.ItemCount
         If i = mCArray.ItemCount Then
            If .currentY + CONST_HEIGHT_COMMITEE > .PageHeight - .MarginBottom Then
               Call PrintCommitte(True)
               blnCommitteePrinted = True
            Else
               Call PrintDetail(i)
            End If
         Else
            Call PrintDetail(i)
         End If
      Next i
   
      If Not blnCommitteePrinted Then
         Call PrintCommitte
      End If
      
      .EndDoc
   
   End With
   
   Call PrintOverlayPageNo(mVSP, , 0)
   
preview_report = True
BEFORE_EXIT:
    Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   Err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function
Private Sub PrintHeaderReport()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String
Dim sCaption3 As String, sCaption4 As String
Dim sCaption5 As String
Dim sHeader As String

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ในเงินทุน
      sCaption1 = gBudgetEquipType.NonGov_Desc & "ค่าเครื่องจักรกล"
   Else
      sCaption1 = gBudgetEquipType.Gov_Desc & "ค่าเครื่องจักรกล"
   End If
   sCaption2 = "หน้าที่ " & mVSP.CurrentPage
   
   sCaption3 = "รายงานการตรวจวัสดุเครื่องจักรกล เพื่อจำหน่าย (จน.6)"
   sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
   sCaption5 = "เลขที่บันทึกข้อความ : " & mPara("DOC_NO")

With mVSP
      
     lngFSize = .FontSize       'เก็บค่า fontsize
     blnFBold = .FontBold       'เก็บค่า fontbold
     tblBorder = .TableBorder   'เก็บค่า tableborder
     
     .FontName = G_FONTNAMETOP
     .FontSize = G_FONTSIZETOP  ' 16
     .TableBorder = tbNone
     '=================  New Line ==================
     .FontBold = True
     .TextAlign = taCenterTop
     .currentX = 751.2
     .currentY = 720

     .Text = sCaption1             '.......ค่าเครื่องจักรกล
     .FontSize = G_FONTSIZEHEADER  'font size 14 ของ "หน้าที่..."
     .FontBold = False
     .TextAlign = taRightTop
     .Text = "" & vbCrLf     'หน้าที่...
     '=================  New Line ==================
     .FontSize = G_FONTSIZETOP  ' 16
     .FontBold = True
     .TextAlign = taCenterTop
     .Text = sCaption3          'รายงานการตรวจพัสดุอื่นๆเพื่อจำหน่าย
     .FontSize = G_FONTSIZEHEADER  '14
     .FontBold = False
     .TextAlign = taRightTop
     .Text = sCaption4 & vbCrLf 'วันที่พิมพ์:............
     
     '=================  New Line ==================
     .FontSize = G_FONTSIZETOP  '16
     .FontBold = True
     .TextAlign = taCenterTop
     .Text = mPara("ORG_NAME") & vbCrLf
     
     .FontSize = G_FONTSIZEHEADER
     .FontBold = False
      
      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "||" & sCaption5, mCol, , , , , , True)
      
     .FontSize = lngFSize       'คืนค่า fontsize
     .FontBold = blnFBold       'คืนค่า fontbold
     .TableBorder = tblBorder   'คืนค่า tableborder

End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail(ByVal Index As Long)
On Error GoTo ErrHandle

Dim sDetail As String
Dim sHeader As String
Dim StartY As Long
Dim lngfontsize As Long
Dim tmpY As Double

   StartY = mVSP.currentY
   lngfontsize = mVSP.FontSize
   mVSP.FontSize = 12
   mVSP.TableBorder = tbBelowHeader
   
   
   sDetail = mCArray.data(Index, CONST_NO) & "|" & mCArray.data(Index, CONST_MAKE_NAME) & "|"
   sDetail = sDetail & mCArray.data(Index, CONST_PART_NAME) & "|" & Format_Number(mCArray.data(Index, CONST_QUANTITY), 0, True) & "|" & mCArray.data(Index, CONST_UNIT_NAME) & "|"
   sDetail = sDetail & mCArray.data(Index, CONST_PRICE) & "|" & mCArray.data(Index, CONST_CURRENT_PRICE) & "|" & mCArray.data(Index, CONST_LAST_SALES_PRICE) & "|"
   sDetail = sDetail & mCArray.data(Index, CONST_FLAG_DISPOSAL_NAME) & VSP_NEW_LINE
   
   
   
   mLastYofData = mVSP.currentY 'protect newpage after addtable
   tmpY = mVSP.currentY
   mVSP.TableBorder = tbColumns
   Call mVSP.AddTable_MAdj(CONST_FORMAT_DETAIL_TABLE, "|" & sDetail, mCol, "0|0|0|0.89|0|0|0|0|0|0")
   mLastYofData = mVSP.currentY
   
   Call CheckNewPageAfterAddtable(mVSP, StartY, mVSP.CurrentPage, mLastYofHeader)
   
   mTotal_CONST_QUANTITY = mTotal_CONST_QUANTITY + val(Format_Number(mCArray.data(Index, CONST_QUANTITY), 2, False))
   mTotal_CONST_PRICE = mTotal_CONST_PRICE + val(Format_Number(mCArray.data(Index, CONST_PRICE), 2, False))
   mTotal_CONST_CURRENT_PRICE = mTotal_CONST_CURRENT_PRICE + val(Format_Number(mCArray.data(Index, CONST_CURRENT_PRICE), 2, False))
   mTotal_CONST_LAST_SALES_PRICE = mTotal_CONST_LAST_SALES_PRICE + val(Format_Number(mCArray.data(Index, CONST_LAST_SALES_PRICE), 2, False))
   
   mVSP.FontSize = lngfontsize
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub
Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

   With mVSP
'
'      lngFSize = .FontSize
'      blnFBold = .FontBold
'      tblBorder = .TableBorder
'
'      .FontName = G_FONTNAMEBOTTOM
'      .FontSize = G_FONTSIZEBOTTOM
'      .FontBold = G_FONTBOLDBOTTOM
'
'      yy = mVSP.currentY
'      XX = mVSP.currentX
'      .currentX = mVSP.MarginLeft
'      .currentY = mVSP.PageHeight - mVSP.MarginBottom + mVSP.TextHei
'      .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'      .TextAlign = taLeftMiddle
'      .Text = "รหัสรายงาน : " & SCREEN_ID
'      .TextAlign = taCenterMiddle
'      .Text = "กรมทางหลวง"
'      .TextAlign = taRightMiddle
'      .Text = "ผู้พิมพ์ : " & gUser.UserName
'      .currentX = XX
'      .currentY = yy
'
'      .FontSize = lngFSize
'      .FontBold = blnFBold
'      .TableBorder = tblBorder
      
   End With
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintFooter")
   Err.Raise gErrhandler.LastErrNo, "PrintFooter", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

'   mVSP.DrawLine mVSP.MarginLeft, mLastYofHeader, mVSP.MarginLeft, mLastYofData 'left line
'   mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, mLastYofHeader, mVSP.PageWidth - mVSP.MarginRight, mLastYofData 'right line
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   If Not mCancelPrintHeaderReport Then
      Call PrintHeaderReport                   'print หัวของ report
   End If
   
   If Not mCancelPrintHeaderTable Then
      Call PrintHeaderTable                    'print หัวของ table
   End If
   '
   Call PrintFooter                            'print ท้ายของ report

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub
Private Sub PrintHeaderTable()
On Error GoTo ErrHandle

Dim lngFSize As Long
Dim blnFBold As Boolean
Dim tblBorder As TableBorderSettings
Dim lngstartY As Long

Dim sCaption As String
Dim sHeader As String
Dim sHeadertable1 As String
Dim sHeadertable2 As String

   sHeadertable1 = "ลำดับที่|รายการ||จำนวน|หน่วยนับ|ราคาซื้อหรือได้มา" & vbCrLf & "(บาท)|"
   sHeadertable1 = sHeadertable1 & "ราคาที่เหลือในปัจจุบัน" & vbCrLf & "(บาท)|"
   sHeadertable1 = sHeadertable1 & "ราคาขายทอด" & vbCrLf & "ตลาดครั้งสุดท้าย(บาท)|ความเห็นของ" & vbCrLf & "คณะกรรมการ"
   sHeadertable2 = " |ชื่อยี่ห้อ|ชื่อพัสดุ||||||"

   With mVSP

      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
      lngstartY = .currentY
      
      .TableBorder = tbAll
      .FontSize = 12
      
      Call .StartTable
      
      Call .AddTable(CONST_FORMAT_HEADER_TABLE, "", sHeadertable1, mCol, , , , , , True)
      Call .AddTable(CONST_FORMAT_HEADER_TABLE, "", sHeadertable2, mCol, , , , , , True)
      
      Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
      Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 9)
      Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
      Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)
      Call .TableCell(2, tcRowSpan, 1, 6, 2, 6)
      Call .TableCell(2, tcRowSpan, 1, 7, 2, 7)
      Call .TableCell(2, tcRowSpan, 1, 8, 2, 8)
      Call .TableCell(2, tcRowSpan, 1, 9, 2, 9)
      Call .TableCell(2, tcColSpan, 1, 2, 1, 3)
      Call .EndTable
      
      .FontSize = lngFSize
      .FontBold = blnFBold
      .TableBorder = tblBorder

   End With
    
   mLastYofHeader = mVSP.currentY
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg

End Sub

Private Sub PrintTotal()
On Error GoTo ErrHandle
Dim sDetail As String
Dim sHeader As String
Dim StartY As Long

   StartY = mVSP.currentY
   
   mVSP.TableBorder = tbColumns
   mVSP.FontSize = 12
   mVSP.TableBorder = tbAll
   sDetail = "||รวม|" & Format_Number(CStr(mTotal_CONST_QUANTITY), 0, True) & "||" & Format_Number(CStr(mTotal_CONST_PRICE), 2, True) & "|"
   sDetail = sDetail & Format_Number(CStr(mTotal_CONST_CURRENT_PRICE), 2, True) & "|" & Format_Number(CStr(mTotal_CONST_LAST_SALES_PRICE), 2, True) & "|"
   
   mLastYofData = mVSP.currentY 'protect newpage after addtable
   Call mVSP.AddTable(CONST_FORMAT_TOTAL_TABLE, sHeader, sDetail, mCol, , , , , , True)
   mLastYofData = mVSP.currentY
   
   Call CheckNewPageAfterAddtable(mVSP, StartY, mVSP.CurrentPage, mLastYofHeader)
   
   mVSP.TableBorder = tbNone

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub

Private Sub PrintCommitte(Optional LastRecord As Boolean = False)
On Error GoTo ErrHandle
Dim sDetail As String
Dim sHeader As String
Dim sMonth As String, sDay As String
Dim sYear As String
Dim lngLineSpacing As Long
Dim tblBorder As TableBorderSettings
Dim i As Long
Dim y1 As Long
Dim arrData() As String

   sYear = Right$(mPara("DOC_DATE"), 4)
   sMonth = Mid(mPara("DOC_DATE"), 4, 2)
   sDay = val(Left$(mPara("DOC_DATE"), 2))
   sMonth = LongMonthTH(val(sMonth))
   
   With mVSP
   
      tblBorder = .TableBorder
      .TableBorder = tbNone
      .FontSize = 14
   
      '/* Check have space for print Commitee ?
      If .currentY + CONST_HEIGHT_COMMITEE > .PageHeight - .MarginBottom Then
         For i = 2 To 11
            Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, i, mLastYofHeader, .currentY)
         Next i
         .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY   'bottom line
         .NewPage
      End If
      
      'set Y from bottom
      
      If LastRecord Then
         Call PrintDetail(mCArray.ItemCount)
      End If
      
      .currentY = .PageHeight - .MarginBottom - CONST_HEIGHT_COMMITEE - 100
      For i = 2 To 11
         Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, i, mLastYofHeader, .currentY)
      Next i
      .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY 'bottom line
      Call PrintTotal
      '*/
      
      .FontSize = 14
   '   Call .AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "||", mCol, , , , , , True)  'เว้นบรรทัด
      'Call .AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "||" & VSP_NEW_LINE, mCol)  'เว้นบรรทัด
      
      sDetail = "||วันที่ " & sDay & " เดือน " & sMonth & " พ.ศ. " & sYear
      Call .AddTable(CONST_FORMAT_DOC_DATE_REPORT, sHeader, sDetail & "", mCol, , , , , , True)
      
      'Call .AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "||" & VSP_NEW_LINE, mCol)  'เว้นบรรทัด
      
      
      sDetail = "ลงนาม||ประธานกรรมการสอบหาข้อเท็จจริง"
      Call .AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & "", mCol, , , , , , True)
      .penStyle = psDot
      y1 = .currentY
      .currentY = .currentY - 85
      Call DrawLineHorizonSpecial(mVSP, mCol(), CONST_FORMAT_COMMITTE_REPORT, 2, 2)
      .currentY = y1
      .penStyle = psSolid
   
   
      sDetail = mPara("COMMITTE_1")
      sDetail = "(|" & sDetail & "|)"
      Call .AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & "", mCol, , , , , , True)
               
      sDetail = mPara("POSITION_1")
      sDetail = "ตำแหน่ง|" & sDetail & "|" & VSP_NEW_LINE
      Call CalText_MAdj(mVSP, CONST_FORMAT_COMMITTE_REPORT, sDetail, 2, "0|0.95|0", arrData, True)
      If UBound(arrData) > 0 Then
         sDetail = mPara("POSITION_1")
         sDetail = "ตำแหน่ง|" & sDetail & VSP_NEW_LINE
         Call .AddTable(CONST_FORMAT_COMMITTE_REPORT_POS, sHeader, sDetail, mCol, , , , , , True)
      Else
         Call .AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail, mCol, , , , , , True)
      End If
      
      sDetail = "ลงนาม||กรรมการ"
      Call .AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & "", mCol, , , , , , True)
      .penStyle = psDot
      y1 = .currentY
      .currentY = .currentY - 85
      Call DrawLineHorizonSpecial(mVSP, mCol(), CONST_FORMAT_COMMITTE_REPORT, 2, 2)
      .currentY = y1
      .penStyle = psSolid
      
      sDetail = mPara("COMMITTE_2")
      sDetail = "(|" & sDetail & "|)"
      Call .AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & "", mCol, , , , , , True)
      
      sDetail = mPara("POSITION_2")
      sDetail = "ตำแหน่ง|" & sDetail & "|" & VSP_NEW_LINE
      Call CalText_MAdj(mVSP, CONST_FORMAT_COMMITTE_REPORT, sDetail, 2, "0|0.95|0", arrData, True)
      If UBound(arrData) > 0 Then
         sDetail = mPara("POSITION_2")
         sDetail = "ตำแหน่ง|" & sDetail & VSP_NEW_LINE
         Call .AddTable(CONST_FORMAT_COMMITTE_REPORT_POS, sHeader, sDetail, mCol, , , , , , True)
      Else
         Call .AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail, mCol, , , , , , True)
      End If
      
      sDetail = "ลงนาม||กรรมการ"
      Call .AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & "", mCol, , , , , , True)
      .penStyle = psDot
      y1 = .currentY
      .currentY = .currentY - 85
      Call DrawLineHorizonSpecial(mVSP, mCol(), CONST_FORMAT_COMMITTE_REPORT, 2, 2)
      .currentY = y1
      .penStyle = psSolid
      
      sDetail = mPara("COMMITTE_3")
      sDetail = "(|" & sDetail & "|)"
      Call .AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & "", mCol, , , , , , True)
      
      sDetail = mPara("POSITION_3")
      sDetail = "ตำแหน่ง|" & sDetail & "|" & VSP_NEW_LINE
      Call CalText_MAdj(mVSP, CONST_FORMAT_COMMITTE_REPORT, sDetail, 2, "0|0.95|0", arrData, True)
      If UBound(arrData) > 0 Then
         sDetail = mPara("POSITION_3")
         sDetail = "ตำแหน่ง|" & sDetail & VSP_NEW_LINE
         Call .AddTable(CONST_FORMAT_COMMITTE_REPORT_POS, sHeader, sDetail, mCol, , , , , , True)
      Else
         Call .AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail, mCol, , , , , , True)
      End If
      
      .TableBorder = tblBorder
   
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCommitte")
   Err.Raise gErrhandler.LastErrNo, "PrintCommitte", gErrhandler.LastErrMsg
End Sub

