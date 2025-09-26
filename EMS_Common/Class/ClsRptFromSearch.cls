VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptFromSearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptFromSearch"
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mGrd As GridEX
Private mDGrd As CGridEX
Private mAgrd As CgrdArray
Private mHeader As String
Private mHeaderFormat As String
Private mDataFormat As String
Private mLock As clsLockUI
Private mSumWidth As Double
Private mReportName As String
Private mPrintColumn As Long
Private mFontSize As Long
Private mMarginLeft As Long
Private mMarginRight As Long
Private mScreenNo As String
Private mReportCondition As String
Private mPaperSize As PaperSizeSettings
Private mOrientation As OrientationSettings
'##################  Modifly  08/06/2004 #############
Private mPaperHeight As Double
Private mPaperWidth As Double
Private mOverleyY As Double
Private mblLastPage As Boolean '07/07/2004

Private mBlnNotShowCondition As Boolean
Private mBlnConditionNotBold As Boolean
Private mBlnPrintOnlyVisible As Boolean

'################## Modified 27/09/2554 ###################
Private mAdjFormat As String

Public Property Let AdjustFormat(pValue As String)
   mAdjFormat = pValue
End Property

Public Property Let PaperHeight(pValue As Double)
   mPaperHeight = pValue
End Property

Public Property Let PaperWidth(pValue As Double)
   mPaperWidth = pValue
End Property

Public Property Let Orientation(pValue As OrientationSettings)
   mOrientation = pValue
End Property

Public Property Let PaperSize(pValue As PaperSizeSettings)
   mPaperSize = pValue
End Property
Public Property Let ReportCondition(pValue As String)
   mReportCondition = pValue
End Property

Public Property Let SCREEN_NO(pValue As String)
   mScreenNo = pValue
End Property

Public Property Let FontSize(pValue As Long)
   mFontSize = pValue
End Property

Public Property Let MarginLeft(pValue As Long)
   mMarginLeft = pValue
End Property

Public Property Let MarginRight(pValue As Long)
   mMarginRight = pValue
End Property

Public Property Let HeaderFormat(pValue As String)
   mHeaderFormat = pValue
End Property

Public Property Let DataFormat(pValue As String)
   mDataFormat = pValue
End Property

Public Property Let PrintColumn(pValue As Long)
   mPrintColumn = pValue
End Property
Public Property Let ReportName(pValue As String)
   mReportName = pValue
End Property

Public Property Let SetVsp(pValue As SVSP)
   Set mVSP = pValue
End Property

Public Property Let GridData(pValue As GridEX)
   Set mGrd = pValue
End Property

Public Property Let DGrd(pValue As CGridEX)
   Set mDGrd = pValue
End Property

Public Property Let GridArr(pValue As CgrdArray)
   Set mAgrd = pValue
End Property

Public Property Let NotShowCondition(pValue As Boolean)
   mBlnNotShowCondition = pValue
End Property

Public Property Let ConditionNotBold(pValue As Boolean)
   mBlnConditionNotBold = pValue
End Property

Public Property Let PrintOnlyVisible(pValue As Boolean)
   mBlnPrintOnlyVisible = pValue
End Property

Public Sub PrintData()
On Error GoTo ErrHandle
   Dim i As Long
   Dim curY As Long
   Dim mCol() As Long
   Call MakeFormat
   With mVSP
      .Orientation = mOrientation
      .PaperSize = mPaperSize
'##################  Modifly  08/06/2004 #############
      If mPaperSize = pprUser Then
         .PaperHeight = mPaperHeight
         .PaperWidth = mPaperWidth
     End If
      .MarginLeft = mMarginLeft
      .MarginRight = mMarginRight
      
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      
      .StartDoc
      .TableBorder = tbColumns
      curY = .currentY
      For i = 1 To mGrd.ItemCount
         
         .FontName = G_FONTNAMEHEADER
         .FontSize = mFontSize
         .FontBold = False
         .CancelPrintFile = False
         If mAdjFormat = "" Then
            Call .AddTable(mDataFormat, "", MakeData(i), mCol)
         Else
            Call .AddTable_MAdj(mDataFormat, MakeData(i), mCol, mAdjFormat)
         End If
         .DrawLine .MarginLeft, .currentY, .MarginLeft, curY
         .DrawLine .PageWidth - .MarginRight, .currentY, .PageWidth - .MarginRight, curY
      Next i
      
      mblLastPage = True '07/07/2004
      
      .EndDoc
   End With
   Call PrintOverlayPageNo(mVSP, , mOverleyY)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintData")
   Err.Raise gErrhandler.LastErrNo, "PrintData", gErrhandler.LastErrMsg
End Sub

Private Function SetAlign(pAlign As jgexAlignmentConstants, pWidth As Double) As String
On Error GoTo ErrHandle
   Dim pPercentW As Long
   pPercentW = Int(((pWidth / mSumWidth) * 100))
   Select Case pAlign
      Case jgexAlignCenter
         SetAlign = "^" & pPercentW
      Case jgexAlignLeft
         SetAlign = "<" & pPercentW
      Case jgexAlignRight
         SetAlign = ">" & pPercentW
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetAlign")
   Err.Raise gErrhandler.LastErrNo, "SetAlign", gErrhandler.LastErrMsg
End Function

Private Sub MakeFormat()
On Error GoTo ErrHandle
   Dim i As Long
   If Len(mHeaderFormat) = 0 Then
      mHeader = ""
      mHeaderFormat = ""
      mDataFormat = ""
      mSumWidth = 0
      For i = 1 To mGrd.Columns.count
         If mGrd.Columns(i).Visible Then
            mSumWidth = mSumWidth + mGrd.Columns(i).Width
            If i <> mGrd.Columns.count Then
               mHeader = mHeader & mGrd.Columns(i).Caption & "|"
            Else
               mHeader = mHeader & mGrd.Columns(i).Caption & VSP_NEW_LINE
            End If
         End If
      Next i
      
      For i = 1 To mGrd.Columns.count
         If mGrd.Columns(i).Width > 0 And mGrd.Columns(i).Visible Then
            If i <> mGrd.Columns.count Then
               mHeaderFormat = mHeaderFormat & SetAlign(mGrd.Columns(i).HeaderAlignment, mGrd.Columns(i).Width) & "|"
               mDataFormat = mDataFormat & SetAlign(mGrd.Columns(i).TextAlignment, mGrd.Columns(i).Width) & "|"
            Else
               mHeaderFormat = mHeaderFormat & SetAlign(mGrd.Columns(i).HeaderAlignment, mGrd.Columns(i).Width) & VSP_NEW_LINE
               mDataFormat = mDataFormat & SetAlign(mGrd.Columns(i).TextAlignment, mGrd.Columns(i).Width) & VSP_NEW_LINE
            End If
         End If
      Next i
   Else
      Dim pData() As String
      Dim p100 As Long
      Dim j As Long
      pData = Split(mHeaderFormat, "|")
      If (InStrRev(mHeaderFormat, ";") = Len(mHeaderFormat)) Then
         mHeaderFormat = Left$(mHeaderFormat, Len(mHeaderFormat) - 1) & VSP_NEW_LINE
      End If
      For i = 1 To mGrd.Columns.count
         If mGrd.Columns(i).Width > 0 And mGrd.Columns(i).Visible Then
            mSumWidth = 100
            p100 = val(Replace(pData(j), "^", ""))
            If i <> mPrintColumn Then
               mHeader = mHeader & mGrd.Columns(i).Caption & "|"
               mDataFormat = mDataFormat & SetAlign(mGrd.Columns(i).TextAlignment, CDbl(p100)) & "|"
            Else
               mHeader = mHeader & mGrd.Columns(i).Caption & VSP_NEW_LINE
               mDataFormat = mDataFormat & SetAlign(mGrd.Columns(i).TextAlignment, CDbl(p100)) & VSP_NEW_LINE
            End If
            j = j + 1
         End If
      Next i
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MakeFormat")
   Err.Raise gErrhandler.LastErrNo, "MakeFormat", gErrhandler.LastErrMsg
End Sub

Private Function MakeData(pRow As Long) As String
On Error GoTo ErrHandle
   Dim i As Long
   Dim pData As String
   Dim pData2 As String
   Dim pColData As String
   Dim d As Double
   pData = ""
   For i = 1 To mPrintColumn
      If mBlnPrintOnlyVisible Then
         If i > mGrd.Columns.count Then
            GoTo NEXT_LOOP
         Else
            If ((mGrd.Columns(i).Width <= 0) Or (Not mGrd.Columns(i).Visible)) Then
               GoTo NEXT_LOOP
            End If
         End If
      End If
      pData = mAgrd.data(pRow, i - 1)
      Select Case mDGrd.ColumnFormat(i)
         Case cfNumber
            pColData = Format(pData, "#,##0")
         Case cfNumberFloat
            d = val(pData) * 100
            d = d / 100
            pColData = Format(d, "#,##0.00")
         Case cfNumberFloat1Digit
            d = val(pData) * 10
            d = d / 10
            pColData = Format(d, "#,##0.0")
         Case cfNumberFloat3Digit
            d = val(pData) * 1000
            d = Fix(d) / 1000
            pColData = Format(d, "#,##0.000")
         Case cfDate
            pColData = BCDate(UserDate(pData, True))
         Case Else
            pColData = pData
      End Select
      If i <> mPrintColumn Then
         pData2 = pData2 & pColData & "|"
      Else
         pData2 = pData2 & pColData & VSP_NEW_LINE
      End If
NEXT_LOOP:
   Next i
   MakeData = pData2
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MakeFormat")
   Err.Raise gErrhandler.LastErrNo, "MakeFormat", gErrhandler.LastErrMsg
End Function

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim blnCondBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption As String
Dim sHeader As String
Dim lngstartY As Long
Dim lngLineSpacing As Long
Dim mCol() As Long
With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   .FontBold = True
   .FontName = G_FONTNAMEHEADER
   .FontSize = mFontSize
   .FontBold = True
   
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP
       
   .TableBorder = tbNone
   .FontSize = 16
   If .CurrentPage = 1 Then
      .CancelPrintFile = False
   Else
      .CancelPrintFile = True
   End If
   '.StartTable
   'Call .AddTable("^5|^90|^5;", "", "|" & mReportName & "|;", mCol)
   '.EndTable
   
   .FontSize = 12
   If .CurrentPage = 1 Then
      .CancelPrintFile = False
   Else
      .CancelPrintFile = True
   End If
   '.StartTable
   If Not mBlnNotShowCondition Then
      blnCondBold = .FontBold
      If mBlnConditionNotBold Then
         .FontBold = False
      End If
      Call .AddTable("<6|<94" & VSP_NEW_LINE, "", "เงื่อนไข : |" & mReportCondition & VSP_NEW_LINE, mCol)
      .FontBold = blnCondBold
   End If
   '.EndTable
         
   lngstartY = .currentY
   .FontSize = mFontSize
   '.TableBorder = tbBoxColumns
   .TableBorder = tbColumns
   '.StartTable
   .DrawLine .MarginLeft, lngstartY, .PageWidth - .MarginRight, lngstartY
   Call .AddTable(mHeaderFormat, "", mHeader, mCol)
   .DrawLine .MarginLeft, .currentY, .MarginLeft, lngstartY
   .DrawLine .PageWidth - .MarginRight, .currentY, .PageWidth - .MarginRight, lngstartY
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   '.EndTable
   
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

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   Dim mCol() As Long
   With mVSP
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   
   '/* 07/07/2004
   If mblLastPage = True Then
      .CancelPrintFile = False
   Else
      .CancelPrintFile = True
   End If
   
   
   If mScreenNo = "EMSS812" Then
      .TableBorder = tbNone
      .AddTable "<5|90|<5" & VSP_NEW_LINE, "", "||", mCol()
      .AddTable "<100|" & VSP_NEW_LINE, "", "หมายเหตุ", mCol()
      .AddTable "<1|<40|<1|<40" & VSP_NEW_LINE, "", "|1. ขอจำหน่ายหรือสั่งจำหน่าย (จน.1)||4. คณะอนุกรรมการพิจารณา", mCol
      .AddTable "<1|<40|<1|<5|<35" & VSP_NEW_LINE, "", "|2. รับรายงานจากคณะกรรมการสอบหาข้อเท็จจริงแล้ว(จน.2)|||4.1 เห็นชอบให้จำหน่าย", mCol
      .AddTable "<1|<5|<35|<1|<5|<35" & VSP_NEW_LINE, "", "||2.1 ควรจำหน่าย|||4.2 ระงับจำหน่าย", mCol
      .AddTable "<1|<5|<35|<1|<40" & VSP_NEW_LINE, "", "||2.2 ควรระงับ||5. คณะกรรมการบริหารเงินทุนฯอนุมัติจำหน่าย", mCol
      .AddTable "<1|<40|<1|<40" & VSP_NEW_LINE, "", "| 3. ส่วนกลางตรวจสอบเอกสารและตรวจภาคสนามที่จำเป็นแล้วที่เสนออนุมัติ||", mCol
   End If
   
   Call PrintFooterGlobal(mVSP, mScreenNo)
   
   .CancelPrintFile = False
   '*/
   
'   If mScreenNo = "EMSS812" Then
'      .TableBorder = tbNone
'      .AddTable "<5|90|<5;", "", "||", mCol()
'      .AddTable "<100|;", "", "หมายเหตุ", mCol()
'      .AddTable "<1|<30|<40|<30;", "", "|1. ตรวจสอบและจัดทำ จน.1|4. จำนวนเครื่องจักรที่ระงับการจำหน่าย|7. ดำเนินการขายทอดตลาด", mCol
'      .AddTable "<1|<30|<70;", "", "|2. เสนอตั้งกรรมการ และดำเนินการสอบหาข้อเท็จจริง จัดทำ จน.2|5. เสนอกรมฯ อนุมัติจำหน่ายเครื่องจักรที่อายุเกิน X เท่า", mCol
'      .AddTable "<1|<30|<70;", "", "|3. ส่วนบริหารฯ ตรวจสอบเอกสารและตรวจสอบภาคสนามสรุปเสนอคณะอนุกรรมการ|6. เสนอคณะกรรมการบริหารเงินทุนฯ จำหน่ายเครื่องจักรที่อายุไม่เกิน X เท่า", mCol
'   End If
   
   
   
   
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   '/* 07/07/2004
   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If
   mOverleyY = mVSP.currentY
   Call PrintHeaderGlobal(mVSP, mReportName, "", "")
   
'   Call PrintHeaderGlobal(mVSP, mReportName, "", GetServerUserDate(True), , , , "<28|^44|>28;")
   Call PrintHeaderTable
   
   
   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If
   End If
   '*/
   
'   Call DrawHeaderFooter(mVSP, mScreenNo, mReportName, "", GetServerUserDate(True))
'   Call PrintHeaderTable
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
