VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSF801_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSF801"
Private Const SCREEN_ID As String = "EMSF801"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private RowIndex As Long
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private mTotal(0) As Double
Private mOverleyY As Long
Private Const CONST_FORMAT_HEADER_REPORT = "<20|^20|>60" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_COMMITTE_REPORT = "^20|>14|^33|<33" & VSP_NEW_LINE
Private Const CONST_FORMAT_COMMITTE_REPORT_2 = "^20|>14|^33|<33" & VSP_NEW_LINE
Private Const CONST_FORMAT_DOC_DATE_REPORT = "^25|>25|>50" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE = "^7|^29|^18|^16|^28" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = "^7|<29|^18|>16|<28" & VSP_NEW_LINE


Private mCArray As CgrdArray

Private Const CONST_COL_COUNT = 11
Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_EQUIP_NAME = 2
Private Const CONST_EQUIP_AUDIT_NAME = 3
Private Const CONST_UNIT_PRICE = 4
Private Const CONST_MARK = 5
Private Const CONST_DOC_NO2 = 6
Private Const CONST_DOH_ID = 7
Private Const CONST_JN1_D_ID = 8
Private Const CONST_FLAG_EQUIP_AUDIT = 9
Private Const CONST_EQ_DOH_NO = 10

Private Const CONST_MAX_ROW = 16
Private lngTextHeight As Long
Private mStartYofHeader As Double
Private Const CONST_HEIGHT_COMMITEE = 4800 'For font 14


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
'   .FontName = G_FONTNAMEDETAIL
'   .FontSize = G_FONTSIZEDETAIL
'   .FontBold = G_FONTBOLDDETAIL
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


Call SET_FormatPage
mVSP.newlineSymbol = VSP_NEW_LINE
mVSP.TableSep = VSP_TABLE_SEP
mVSP.StartDoc

mVSP.FontName = G_FONTNAMEDETAIL
mVSP.FontSize = G_FONTSIZEDETAIL
mVSP.FontBold = G_FONTBOLDDETAIL
mVSP.TableBorder = tbColumns

For i = 1 To mCArray.ItemCount
   Call PrintDetail(i)
Next

Call PrintCommitte

mVSP.EndDoc
Call PrintOverlayPageNo(mVSP, , mOverleyY)
preview_report = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   Err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Sub PrintCommitte()
On Error GoTo ErrHandle
Dim sDetail As String
Dim sHeader As String
Dim sMonth As String, sDay As String
Dim sYear As String
Dim lngLineSpacing As Long
Dim tblBorder As TableBorderSettings
Dim i As Long

   sYear = Right$(mPara("DOC_DATE"), 4)
   sMonth = Mid(mPara("DOC_DATE"), 4, 2)
   sDay = Left$(mPara("DOC_DATE"), 2)
   sMonth = LongMonthTH(val(sMonth))
   
   tblBorder = mVSP.TableBorder
   mVSP.TableBorder = tbNone

   
   'If (lngTextHeight * 8) > ((mVSP.PageHeight - mVSP.MarginBottom) - mVSP.currentY) Then
   '   mVSP.NewPage
   '   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "|||;", mCol)
   '   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "|||;", mCol)
   '   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "|||;", mCol)
   'End If
   
   '/* Check have space for print Commitee ?
   If mVSP.currentY + CONST_HEIGHT_COMMITEE > mVSP.PageHeight - mVSP.MarginBottom Then
      For i = 1 To 6
         Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, i, mStartYofHeader, mVSP.currentY)
      Next i
      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'bottom line
      mVSP.NewPage
   End If
   
   'set Y from bottom
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom - CONST_HEIGHT_COMMITEE
   For i = 1 To 6
      Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, i, mStartYofHeader, mVSP.currentY)
   Next i
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'bottom line
   Call PrintTotal
   '*/
   
   
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "|||" & VSP_NEW_LINE, mCol)

   
   sDetail = "||วันที่  " & val(sDay) & "  เดือน  " & sMonth & "  พ.ศ. " & sYear
   Call mVSP.AddTable(CONST_FORMAT_DOC_DATE_REPORT, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   
   
   sDetail = "...................................................."
   sDetail = "|ลงนาม |" & sDetail & "|ประธานกรรมการตรวจสอบพัสดุ"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   sDetail = mPara("COMMITTE_1")
   sDetail = "|(|" & sDetail & "|) ประจำปี หรือที่แต่งตั้งขึ้น"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT_2, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   sDetail = mPara("POSITION_1")
   sDetail = "|ตำแหน่ง |" & sDetail & "|"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   
   
   
   sDetail = "...................................................."
   sDetail = "|ลงนาม |" & sDetail & "|กรรมการ"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   sDetail = mPara("COMMITTE_2")
   sDetail = "|(|" & sDetail & "|)"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT_2, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   sDetail = mPara("POSITION_2")
   sDetail = "|ตำแหน่ง |" & sDetail & "|"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   
   
   sDetail = "...................................................."
   sDetail = "|ลงนาม |" & sDetail & "|กรรมการ"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   sDetail = mPara("COMMITTE_3")
   sDetail = "|(|" & sDetail & "|)"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT_2, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   sDetail = mPara("POSITION_3")
   sDetail = "|ตำแหน่ง |" & sDetail & "|"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & VSP_NEW_LINE, mCol)
   
   
   

   
   mVSP.TableBorder = tblBorder

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCommitte")
   Err.Raise gErrhandler.LastErrNo, "PrintCommitte", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTotal()
On Error GoTo ErrHandle
Dim sDetail As String
Dim sHeader As String
Dim StartY As Long

   
   mVSP.TableBorder = tbColumns
   
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   sDetail = "||รวม|" & Format_Number(CStr(mTotal(0)), 2, True) & "|" & VSP_NEW_LINE
   
   'If lngTextHeight + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
   '   mVSP.NewPage
   'End If
   StartY = mVSP.currentY
   Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, sHeader, sDetail, mCol)
   
   mVSP.DrawLine mVSP.MarginLeft, StartY, mVSP.MarginLeft, mVSP.currentY 'left
   mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, StartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'right
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'bottom
   
   mVSP.TableBorder = tbNone
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub


Private Sub PrintDetail(ByVal Index As Long)
On Error GoTo ErrHandle
Dim sDetail As String
Dim sHeader As String
Dim StartY As Long
Dim lngMaxRow As Long

lngMaxRow = val(mVSP.CurrentPage) * val(CONST_MAX_ROW)

'If Index > lngMaxRow Then   'check ว่า จำนวน record มากกว่าในแต่ละหน้าหรือยัง
'   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'   mVSP.NewPage
'End If

If mVSP.currentY + CONST_HEIGHT_COMMITEE > mVSP.PageHeight - mVSP.MarginBottom Then
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'bottom line
   mVSP.NewPage
End If

StartY = mVSP.currentY

sDetail = mCArray.data(Index, CONST_NO) & "|" & mCArray.data(Index, CONST_EQUIP_NAME) & "|"
sDetail = sDetail & mCArray.data(Index, CONST_EQ_DOH_NO) & "|" & Format_Number(mCArray.data(Index, CONST_UNIT_PRICE), 2, True) & "|"
sDetail = sDetail & mCArray.data(Index, CONST_MARK) & VSP_NEW_LINE


Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, sHeader, sDetail, mCol)

If Index = 1 Then lngTextHeight = mVSP.currentY - StartY   ' เก็บความสูงของ text

mVSP.DrawLine mVSP.MarginLeft, StartY, mVSP.MarginLeft, mVSP.currentY 'left line
mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, StartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'right line

'If mVSP.TextHei + mVSP.currentY > mVSP.PageHeight - mVSP.MarginBottom Then
'   mVSP.NewPage
'End If

mTotal(0) = mTotal(0) + val(Format_Number(mCArray.data(Index, CONST_UNIT_PRICE), 2, False))

  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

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
sCaption2 = ""

sCaption3 = "บัญชีเครื่องจักรกล ที่ควรจำหน่าย" & "(จน.1)"
sCaption4 = "วันที่พิมพ์ : " & mPara("DATETIME")
sCaption5 = "เลขที่บันทึกข้อความ : " & mPara("DOC_NO")

With mVSP
      
     lngFSize = .FontSize
     blnFBold = .FontBold
     tblBorder = .TableBorder
     
     .FontName = G_FONTNAMETOP
     .FontSize = G_FONTSIZETOP  ' 16
     .TableBorder = tbNone
     '=================  New Line ==================
     .FontBold = True
     .TextAlign = taCenterTop
     .Text = sCaption1
     .FontSize = G_FONTSIZEHEADER  '14
     .FontBold = False
     .TextAlign = taRightTop
     .Text = sCaption2 & vbCrLf
     '=================  New Line ==================
     .FontSize = G_FONTSIZETOP  ' 16
     .FontBold = True
     .TextAlign = taCenterTop
     .Text = sCaption3
     .FontSize = G_FONTSIZEHEADER  '14
     .FontBold = False
     .TextAlign = taRightTop
     .Text = sCaption4 & vbCrLf
     
     '=================  New Line ==================
     .FontSize = G_FONTSIZETOP  '14
     .FontBold = True
     .TextAlign = taCenterTop
     .Text = mPara("ORG_NAME") & vbCrLf
      
     .FontSize = G_FONTSIZEHEADER  '14
     .FontBold = False
      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "||" & sCaption5 & VSP_NEW_LINE, mCol)
      
     .FontSize = lngFSize
     .FontBold = blnFBold
     .TableBorder = tblBorder

End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption As String
Dim sHeader As String
Dim lngstartY As Long

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   lngstartY = .currentY
   
   
   .FontName = G_FONTNAMEHEADER
   .FontSize = G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
       
   mStartYofHeader = .currentY
       
       
   .TableBorder = tbColumns
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   '########################  Line 1 ##################################
   sCaption = "ลำดับที่|ชื่อ|หมายเลขเครื่อง" & vbCrLf & "จักรกล|ราคาซื้อ หรือ ได้มา" & vbCrLf & "(บาท)|หมายเหตุ" & VSP_NEW_LINE
   
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, sHeader, sCaption, mCol, , , , , False)
   
   
   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.MarginLeft, mVSP.currentY
   .DrawLine mVSP.PageWidth - mVSP.MarginRight, lngstartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder
   
End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

If Not mCancelPrintHeaderReport Then
   Call PrintHeaderReport
End If

If Not mCancelPrintHeaderTable Then
   Call PrintHeaderTable
End If

Call PrintFooter

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooter()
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
   
   
End Sub

