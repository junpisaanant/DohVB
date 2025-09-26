VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSF823"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSF823"
Private Const SCREEN_ID As String = "EMSF823"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private mCArray As CgrdArray
Private mOverleyY As Long
Private Const CONST_FORMAT_HEADER_TABLE = "^8|^25|^27|^12|^12|^12|^20|^20" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "^8|<25|<27|^12|^12|^12|<20|<20" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 12
Private Const CONST_INDEX_NO = 0
Private Const CONST_INDEX_DESC = 1
Private Const CONST_MACHINE = 2
Private Const CONST_PER_FROM = 3
Private Const CONST_PER_TO = 4
Private Const CONST_PER_AVERAGE = 5
Private Const CONST_MAINTANCE = 6
Private Const CONST_LEVEL = 7
Private Const CONST_USR_CRATE = 8
Private Const CONST_USR_DATE_CRATE = 9
Private Const CONST_USR_EDIT = 10
Private Const CONST_USR_DATE_EDIT = 11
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
Public Function ExcelPrint(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Sub SET_FormatPage()
On Error GoTo ErrHandle

With mVSP

    .MarginTop = G_MARGINTOP
    .MarginBottom = G_MARGINBOTTOM
    .MarginLeft = G_MARGINLEFT
    .MarginRight = G_MARGINRIGHT
    .PaperSize = pprA4
    .Orientation = orLandscape
    .TableBorder = tbNone
    
End With
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SET_FormatPage")
    Err.Raise gErrhandler.LastErrNo, "SET_FormatPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

Call PrintHeaderReport     'print หัวของ report
Call PrintHeaderTable      'print หัวของ table

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderReport()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

   With mVSP
'*****************เก็บค่าเก่า********************
      blnFBold = .FontBold
      lngFSize = .FontSize
      tblBorder = .TableBorder
'************************************************

      .FontName = G_FONTNAMETOP
      .FontBold = G_FONTBOLDTOP
      .FontSize = G_FONTSIZETOP
      .TableBorder = tbNone
      .TextAlign = taCenterTop
      .Text = "หลักเกณฑ์การพิจารณาดัชนีสภาพเครื่องจักรกล" & vbCrLf
      Call .AddTable(CONST_FORMAT_HEADER_TABLE, "", "|||||||", mCol, , , , , , True)
      
'*****************คืนค่าเก่า********************
      .FontBold = blnFBold
      .FontSize = lngFSize
      .TableBorder = tblBorder
'************************************************
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg

End Sub
Private Function preview_report(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim i As Long

   Call SET_FormatPage
   With mVSP
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      .StartDoc
'*****************เก็บค่าเก่า********************
      blnFBold = .FontBold
      lngFSize = .FontSize
      tblBorder = .TableBorder
'************************************************
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      For i = 1 To mCArray.ItemCount
         Call PrintDetail(i)
      Next
'*****************คืนค่าเก่า********************
      .FontBold = blnFBold
      .FontSize = lngFSize
      .TableBorder = tblBorder
'************************************************
      .EndDoc
      Call PrintOverlayPageNo(mVSP, , mOverleyY)
   End With
   preview_report = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Function

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sDetail As String

sDetail = "ดัชนี|ดัชนีสภาพโดยย่อ|สภาพเครื่องจักรกล|ช่วงประสิทธิภาพจาก(%)|ช่วงประสิทธิภาพถึง(%)|ประสิทธิภาพเฉลี่ย(%)|การซ่อมบำรุง|ระดับการซ่อม" & VSP_NEW_LINE

   With mVSP
'*****************เก็บค่าเก่า********************
      blnFBold = .FontBold
      lngFSize = .FontSize
      tblBorder = .TableBorder
'************************************************
      
      .FontBold = True
      .FontSize = G_FONTSIZEHEADER
      .FontName = G_FONTNAMEHEADER
      .TableBorder = tbAll
      .StartTable
      Call .AddTable(CONST_FORMAT_HEADER_TABLE, "", sDetail, mCol, , , , , , True)
      Call .AddTable(CONST_FORMAT_HEADER_TABLE, "", "|||||||", mCol, , , , , , True)
      Call .AddTable(CONST_FORMAT_HEADER_TABLE, "", "|||||||", mCol, , , , , , True)
      Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 1, 8)
      Call .TableCell(3, tcRowSpan, 1, 1, 2, 1)
      Call .TableCell(3, tcRowSpan, 1, 2, 2, 2)
      Call .TableCell(3, tcRowSpan, 1, 3, 2, 3)
      Call .TableCell(3, tcRowSpan, 1, 4, 2, 4)
      Call .TableCell(3, tcRowSpan, 1, 5, 2, 5)
      Call .TableCell(3, tcRowSpan, 1, 6, 2, 6)
      Call .TableCell(3, tcRowSpan, 1, 7, 2, 7)
      Call .TableCell(3, tcRowSpan, 1, 8, 2, 8)
      .EndTable
      
'*****************คืนค่าเก่า********************
      .FontBold = blnFBold
      .FontSize = lngFSize
      .TableBorder = tblBorder
'************************************************


      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub
Private Sub PrintDetail(ByVal Index As Long)
On Error GoTo ErrorHandle

Dim sDetail As String

   sDetail = mCArray.data(Index, CONST_INDEX_NO) & "|" & mCArray.data(Index, CONST_INDEX_DESC) & "|" & mCArray.data(Index, CONST_MACHINE)
   sDetail = sDetail & "|" & mCArray.data(Index, CONST_PER_FROM) & "|" & mCArray.data(Index, CONST_PER_TO) & "|" & mCArray(Index, CONST_PER_AVERAGE)
   sDetail = sDetail & "|" & mCArray.data(Index, CONST_MAINTANCE) & "|" & mCArray.data(Index, CONST_LEVEL)
   Call mVSP.AddTable(CONST_FORMAT_DETAIL, "", sDetail, mCol, , , , , , , True)
   
BEFORE_EXIT:
   Exit Sub
ErrorHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub


