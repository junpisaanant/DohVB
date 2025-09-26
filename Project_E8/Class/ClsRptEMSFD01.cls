VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSFD01"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSFD01"
Private Const SCREEN_ID As String = "EMSFD01"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private mCArray As CgrdArray
Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean
Private mTotal_CONST_QUANTITY As Double
Private mTotal_CONST_UNIT As Double
Private mTotal_CONST_TOTAL As Double
Private mOverleyY As Long
Private Const CONST_FORMAT_HEADER_REPORT = "<20|^20|>60" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_GROUP_TABLE = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_COMMITTE_REPORT = ">35|^30|<35" & VSP_NEW_LINE
Private Const CONST_FORMAT_COMMITTE_REPORT_POS = ">35|<65" & VSP_NEW_LINE
Private Const CONST_FORMAT_DOC_DATE_REPORT = "^20|>20|>60" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE = "^200|^500|^600|^520|^230|^400|^500|^520" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_TABLE = "^200|<500|<600|<520|>230|>400|>500|<520" & VSP_NEW_LINE
Private Const CONST_FORMAT_TOTAL_TABLE = " ^200|<500|^600|<520|>230|>400|>500|<520" & VSP_NEW_LINE

Private Enum GCOL
   C_ORDER_NO = 0 ' ลำดับ
   
   C_OFF_EQ_TYPE_NAME
   C_OFF_EQ_MAKE_NAME
   C_ASSET_OFF_EQ_NAME
   
   C_OFF_EQ_NO
   
   C_QUANTITY_D
   C_UNIT_PRICE_D
   C_TOTAL_D
   
   C_JN5_REMARK
   
   '----- Hidden Field
   C_OFF_EQ_TYPE_CODE
   C_ASSET_OFF_EQ_CODE

   C_OFF_EQ_MAKE_CODE
   
   C_JN5_D_ID
   C_OFF_EQ_ID
   C_SURVEY_ID
   C_FLAG_DISPOSAL
   C_OFF_EQ_MAKE_ID
   C_FLAG_APPROVE
   C_UNIT_SHORT_NAME

   C_OFF_EQ_SERIAL_NO
   C_ASSET_OFF_EQ_ID
   
   C_OFF_EQ_MODEL
   C_OFF_EQ_PROPERTY
   C_OFF_EQ_TYPE_ID
   C_UNIT_ID
   
   C_PRICE ' A4_GetOffEqAudit
   
   C_QUANTITY
   C_UNIT_PRICE
   C_TOTAL

   C_COUNT
End Enum


Private mExcel As Object
Private mLastYofHeader As Double
Private mLastYofData As Double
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
    Call mCArray.init(GCOL.C_COUNT)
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
Private Function clsReport_ExcelPrint(errcode As Long) As Boolean

End Function
Public Function ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function
Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
If mVSP Is Nothing Then GoTo BEFORE_EXIT
clsReport_Previews = preview_report(errcode)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function
Private Function clsReport_Prints(errcode As Long) As Boolean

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

Private Function preview_report(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim k As Long
Dim l As Long
Dim StartY As Long



   Call SET_FormatPage
   
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.StartDoc
   
   mVSP.FontName = G_FONTNAMEDETAIL
   'mVSP.FontSize = G_FONTSIZEDETAIL
   mVSP.FontSize = 12
   mVSP.FontBold = G_FONTBOLDDETAIL
   mVSP.TableBorder = tbColumns


   For i = 1 To mCArray.ItemCount
      If i = mCArray.ItemCount Then
         '/* Check have space for print Commitee ?
         If mVSP.currentY + CONST_HEIGHT_COMMITEE > mVSP.PageHeight - mVSP.MarginBottom Then
            For j = 1 To 9
               Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, j, mLastYofHeader, mVSP.currentY)
            Next j
            mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'bottom line
            mVSP.NewPage
         End If
      End If
      Call PrintDetail(i)
   Next i

'l = mCArray.ItemCount \ 21
'If mCArray.ItemCount <= 21 Then
'   For i = 1 To mCArray.ItemCount
'      Call PrintDetail(i)
'   Next
'
'   For j = 0 To (21 - (mCArray.ItemCount - (l * 21)))
'      k = mCArray.ItemCount + j
'      If k < 21 Then
'         StartY = mVSP.currentY
'         Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, "", "|||||||", mCol, , , , , , True)
'         mVSP.DrawLine mVSP.MarginLeft, StartY, mVSP.MarginLeft, mVSP.currentY
'         mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, StartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'      End If
'   Next
'   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'Else
'   For i = 1 To mCArray.ItemCount
'      Call PrintDetail(i)
'      If i Mod 21 = 0 Then
'         mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'         Call mVSP.NewPage
'      End If
'   Next
'   For j = 1 To (21 - (mCArray.ItemCount - (l * 21)))
'      k = mCArray.ItemCount + j
'      StartY = mVSP.currentY
'      Call mVSP.AddTable(CONST_FORMAT_DETAIL_TABLE, "", "|||||||", mCol, , , , , , True)
'      mVSP.DrawLine mVSP.MarginLeft, StartY, mVSP.MarginLeft, mVSP.currentY
'      mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, StartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'   Next
'   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'
'End If
'Call PrintTotal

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
   
   If mPara("PRODUCT_TYPE") = PRODUCT_TYPE_SURVEY Then
      sCaption3 = "บัญชีครุภัณฑ์สำรวจที่ควรจำหน่าย (จน.5)"
   Else
      sCaption3 = "บัญชีครุภัณฑ์สำนักงานที่ควรจำหน่าย (จน.5)"
   End If
   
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
     .currentX = 751.2
     .currentY = 720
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
     .FontSize = G_FONTSIZETOP '16
     .FontBold = True
     .TextAlign = taCenterTop
     .Text = mPara("ORG_NAME") & vbCrLf
      
      .FontBold = False
      .FontSize = G_FONTSIZEHEADER
      
      Call .AddTable(CONST_FORMAT_HEADER_REPORT, sHeader, "||" & sCaption5, mCol, , , , , , True)
      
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
Private Sub PrintDetail(ByVal Index As Long)
On Error GoTo ErrHandle

Dim sDetail As String
Dim sHeader As String
Dim StartY As Long

StartY = mVSP.currentY

sDetail = mCArray.data(Index, GCOL.C_ORDER_NO) & "|" & mCArray.data(Index, GCOL.C_OFF_EQ_MAKE_NAME) & "|"
sDetail = sDetail & mCArray.data(Index, GCOL.C_ASSET_OFF_EQ_NAME) & "|" & mCArray.data(Index, GCOL.C_OFF_EQ_NO) & "|" & Format_Number(mCArray.data(Index, GCOL.C_QUANTITY_D), 0, True) & "|"
sDetail = sDetail & mCArray.data(Index, GCOL.C_UNIT_PRICE_D) & "|" & mCArray.data(Index, GCOL.C_TOTAL_D) & "|" & mCArray.data(Index, GCOL.C_JN5_REMARK) & VSP_NEW_LINE

mVSP.TableSep = VSP_TABLE_SEP
mLastYofData = mVSP.currentY 'protect newpage after addtable
Call mVSP.AddTable_MAdj(CONST_FORMAT_DETAIL_TABLE, sDetail, mCol, "0|0|0|0|0.86|0|0|0")

mLastYofData = mVSP.currentY
'mVSP.TableSep = "|;"

Call CheckNewPageAfterAddtable(mVSP, StartY, mVSP.CurrentPage, mLastYofHeader)

mTotal_CONST_QUANTITY = mTotal_CONST_QUANTITY + val(Format_Number(mCArray.data(Index, GCOL.C_QUANTITY_D), 2, False))
mTotal_CONST_UNIT = mTotal_CONST_UNIT + val(Format_Number(mCArray.data(Index, GCOL.C_UNIT_PRICE_D), 2, False))
mTotal_CONST_TOTAL = mTotal_CONST_TOTAL + val(Format_Number(mCArray.data(Index, GCOL.C_TOTAL_D), 2, False))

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

   mVSP.DrawLine mVSP.MarginLeft, mLastYofHeader, mVSP.MarginLeft, mLastYofData 'left line
   mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, mLastYofHeader, mVSP.PageWidth - mVSP.MarginRight, mLastYofData 'right line
   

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
Call PrintFooter                            'print ท้ายของ report

If Not mCancelPrintHeaderTable Then
   Call PrintHeaderTable                    'print หัวของ table
End If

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

    With mVSP

        lngFSize = .FontSize
        blnFBold = .FontBold
        tblBorder = .TableBorder
        lngstartY = .currentY
        
         .FontName = G_FONTNAMEHEADER
         .FontSize = 12
         .FontBold = G_FONTBOLDHEADER
         .TableBorder = tbAll
         
         Call .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_TABLE, " ", "ลำดับที่|รายการ||หมายเลขครุภัณฑ์|จำนวน|ราคาที่ซื้อหรือได้มา||หมายเหตุ", mCol, , , , , , True)
         Call .AddTable(CONST_FORMAT_HEADER_TABLE, " ", "|ชื่อยี่ห้อ|ชื่อครุภัณฑ์|||ราคาต่อหน่วย|ราคารวม||", mCol, , , , , , True)
         Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
         Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 1)
         Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
         Call .TableCell(taCenterMiddle, tcAlign, 1, 4, 2, 4)
         Call .TableCell(2, tcRowSpan, 1, 8, 2, 8)
         Call .TableCell(taCenterMiddle, tcAlign, 1, 8, 2, 8)
         Call .TableCell(2, tcColSpan, 1, 2, 1, 3)
         Call .TableCell(2, tcColSpan, 1, 6, 1, 7)
         Call .TableCell("ราคาที่ซื้อหรือได้มา", tcText, 1, 6)
         Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)
         Call .TableCell(taCenterMiddle, tcAlign, 1, 5, 2, 5)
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

   sDetail = "|||รวม|" & Format_Number(CStr(mTotal_CONST_QUANTITY), 0, True) & "||" & Format_Number(CStr(mTotal_CONST_TOTAL), 2, True) & "|"
   
   mLastYofData = mVSP.currentY 'protect newpage after addtable
   Call mVSP.AddTable(CONST_FORMAT_TOTAL_TABLE, sHeader, sDetail, mCol, , , , , , True)
   mLastYofData = mVSP.currentY
   
   Call CheckNewPageAfterAddtable(mVSP, StartY, mVSP.CurrentPage, mLastYofHeader)
   
   mVSP.DrawLine mVSP.MarginLeft, StartY, mVSP.MarginLeft, mVSP.currentY
   mVSP.DrawLine mVSP.PageWidth - mVSP.MarginRight, StartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   
   mVSP.TableBorder = tbNone

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub

Private Sub PrintCommitte()
On Error GoTo ErrHandle
Dim sDetail As String
Dim sHeader As String
Dim sMonth As String, sDay As String
Dim sYear As String
Dim lngLineSpacing As Long
Dim tblBorder As TableBorderSettings
Dim i As Long
Dim arrData() As String

   sYear = right$(mPara("DOC_DATE"), 4)
   sMonth = Mid(mPara("DOC_DATE"), 4, 2)
   sDay = val(left$(mPara("DOC_DATE"), 2))
   sMonth = LongMonthTH(val(sMonth))
   
   tblBorder = mVSP.TableBorder
   mVSP.TableBorder = tbNone
   mVSP.FontSize = 14



'   '/* Check have space for print Commitee ?
'   If mVSP.currentY + CONST_HEIGHT_COMMITEE > mVSP.PageHeight - mVSP.MarginBottom Then
'      For i = 1 To 9
'         Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, i, mLastYofHeader, mVSP.currentY)
'      Next i
'      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'bottom line
'      mVSP.NewPage
'   End If
   
   'set Y from bottom
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom - CONST_HEIGHT_COMMITEE
   For i = 1 To 9
      Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_DETAIL_TABLE, i, mLastYofHeader, mVSP.currentY)
   Next i
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'bottom line
   Call PrintTotal
   '*/







   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "||", mCol, , , , , , True) 'เว้นบรรทัด
   'Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "||", mCol, , , , , , True, , , , , , True)  'เว้นบรรทัด
   
   sDetail = "||วันที่ " & sDay & " เดือน " & sMonth & " พ.ศ. " & sYear
   Call mVSP.AddTable(CONST_FORMAT_DOC_DATE_REPORT, sHeader, sDetail & "", mCol, , , , , , True)
   
   'Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, "||", mCol, , , , , , True)  'เว้นบรรทัด
   
   sDetail = ".............................................."
   sDetail = "ลงนาม|" & sDetail & " |    ประธานกรรมการตรวจสอบครุภัณฑ์"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & "", mCol, , , , , , True)
   
   sDetail = mPara("COMMITTE_1")
   sDetail = "(|" & sDetail & "|)   ประจำปี หรือที่แต่งตั้งขึ้น"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & "", mCol, , , , , , True)
   
   sDetail = mPara("POSITION_1")
   sDetail = "ตำแหน่ง|" & sDetail & "|" & VSP_NEW_LINE
   Call CalText_MAdj(mVSP, CONST_FORMAT_COMMITTE_REPORT, sDetail, 2, "0|0.95|0", arrData, True)
   If UBound(arrData) > 0 Then
      sDetail = mPara("POSITION_1")
      sDetail = "ตำแหน่ง|" & sDetail & VSP_NEW_LINE
      Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT_POS, sHeader, sDetail, mCol, , , , , , True)
   Else
      Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail, mCol, , , , , , True)
   End If
   
   
   sDetail = ".............................................."
   sDetail = "ลงนาม|" & sDetail & " |    กรรมการ"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & "", mCol, , , , , , True)
   
   sDetail = mPara("COMMITTE_2")
   sDetail = "(|" & sDetail & "|)"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & "", mCol, , , , , , True)
   
   sDetail = mPara("POSITION_2")
   sDetail = "ตำแหน่ง|" & sDetail & "|" & VSP_NEW_LINE
   Call CalText_MAdj(mVSP, CONST_FORMAT_COMMITTE_REPORT, sDetail, 2, "0|0.95|0", arrData, True)
   If UBound(arrData) > 0 Then
      sDetail = mPara("POSITION_2")
      sDetail = "ตำแหน่ง|" & sDetail & VSP_NEW_LINE
      Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT_POS, sHeader, sDetail, mCol, , , , , , True)
   Else
      Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail, mCol, , , , , , True)
   End If
   
   
   
   sDetail = ".............................................."
   sDetail = "ลงนาม|" & sDetail & " |    กรรมการ"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & "", mCol, , , , , , True)
   
   sDetail = mPara("COMMITTE_3")
   sDetail = "(|" & sDetail & "|)"
   Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail & "", mCol, , , , , , True)
   
   sDetail = mPara("POSITION_3")
   sDetail = "ตำแหน่ง|" & sDetail & "|" & VSP_NEW_LINE
   Call CalText_MAdj(mVSP, CONST_FORMAT_COMMITTE_REPORT, sDetail, 2, "0|0.95|0", arrData, True)
   If UBound(arrData) > 0 Then
      sDetail = mPara("POSITION_3")
      sDetail = "ตำแหน่ง|" & sDetail & VSP_NEW_LINE
      Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT_POS, sHeader, sDetail, mCol, , , , , , True)
   Else
      Call mVSP.AddTable(CONST_FORMAT_COMMITTE_REPORT, sHeader, sDetail, mCol, , , , , , True)
   End If
   
   
   mVSP.TableBorder = tblBorder

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCommitte")
   Err.Raise gErrhandler.LastErrNo, "PrintCommitte", gErrhandler.LastErrMsg
End Sub


