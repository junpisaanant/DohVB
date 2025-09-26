VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF102"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False


Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSF102"
Private Const SCREEN_ID = "EMSF102"
Private Const TITLE_NAME = "โอนย้ายเครื่องจักรกลนอกเงินทุน ฯ เข้างานเงินทุน ฯ"
Private Const TITLE_NAME2 = "เลขที่หนังสืออนุมัติ "

Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"

Private Const COLUMN_FORMAT  As String = "^6|^12|^12|^10|^10|^10|^10|^10;"
Private Const DETAIL_FORMAT  As String = "^6|^12|^12|>10|^10|^10|>10|>10;"
Private Const SUM_FORMAT As String = "^6|^12|^12|>10|^10|^10|>10|>10;"

Private Const CONST_COUNT = 21
Private Const CONST_NO = 0
Private Const CONST_BUDGET_DOH_NO = 1 'หมายเลขรหัสกรม
Private Const CONST_FUND_DOH_NO = 2 'หมายเลขเครื่องจักรในเงินทุน
Private Const CONST_COST = 3 'ราคาเครื่องจักรที่ซื้อมา
Private Const CONST_ECO_LIFE_MOF = 4 'อายุมาตรฐานกรมบัญชีกลาง
Private Const CONST_ECO_LIFE_USED = 5 'อายุใช้งานจริง
Private Const CONST_DEPREC_ACCR = 6 'ค่าเสื่อมสะสม ณ. วันที่โอนย้าย
Private Const CONST_COST_EQUIP = 7 'มูลค่าสุทธิ


Private mCgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Dim RowCount As Long
Dim pDataReturn() As String
Dim pData() As String




Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Set mCgrdArray = Nothing
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    Call mParam.Add(varItem, strName)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
'Set mcgrdArray = RHS
   Set mCgrdArray = RHS
   mCgrdArray.init (CONST_COUNT)

End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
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
    Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub
Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   Set mExcel = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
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

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   'Set mcgrdArray = New CgrdArray
   If Not Operate(errcode) Then
      Previews = False
   Else
      Previews = True
   End If



   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function






Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim str1 As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   Dim pCol() As Long
   Dim strDoh_id As String
   Dim strCreate_date As String
   Dim strUpdate_date As String
   With mVSP

      'TextAlign = mVSP.TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub

      Call PrintFooter
      strCreate_date = frmEMSS107.mskDate(0).Text
      strUpdate_date = frmEMSS107.mskDate(1).Text
      strDoh_id = frmEMSS107.txtDoc_NO.Text
      str1 = "ลงวันที่ " & strCreate_date & " วันที่อนุมัติ " & strUpdate_date
      ' ======= Default Report Head  ================

      .TableBorder = tbNone

      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP

      .TextAlign = taCenterTop
      .Text = TITLE_NAME
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE
      .TextAlign = taRightTop
      .Text = "หน้าที่ : " & mVSP.CurrentPage

      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP
      .TextAlign = taCenterTop
      .Text = TITLE_NAME2 & Space$(3) & strDoh_id & Space$(3) & str1
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE
      .TextAlign = taRightTop
      strDate = Left$(GetServerUserDate(True), 16)
      .Text = "วันที่พิมพ์ : " & strDate

       Call .AddTable(C_HEAD_FILE_FORMAT, "", "||;", pCol)


      Call PrintHeader


      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

'   mVSP.TextAlign = TextAlign

   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String

   If Not mblnPrintHeader Then Exit Sub


   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbAll

   sTableHead = "ลำดับที่|หมายเลขรหัสกรม|หมายเลขเครื่องจักรกล|ราคาเครื่องจักร|อายุมาตรฐาน|อายุใช้งาน|ค่าเสื่อมสะสม|มูลค่าสุทธิ;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())


   mVSP.TableBorder = tbNone

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub





Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim Row_Num As Long
Dim strPrint As String
Dim pCol() As Long
 With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll

      For i = 1 To mCgrdArray.ItemCount
         strPrint = Format(i, "#,##0") & "|" & _
                     mCgrdArray(i, CONST_BUDGET_DOH_NO) & "|  " & _
                     mCgrdArray(i, CONST_FUND_DOH_NO) & "|  " & _
                     Format(mCgrdArray(i, CONST_COST), "#,##0.00") & "|  " & _
                     mCgrdArray(i, CONST_ECO_LIFE_MOF) & "|  " & _
                     mCgrdArray(i, CONST_ECO_LIFE_USED) & "|  " & _
                     Format(mCgrdArray(i, CONST_DEPREC_ACCR), "#,##0.00") & "|  " & _
                     Format(mCgrdArray(i, CONST_COST_EQUIP), "#,##0.00") & ""


         Call mVSP.AddTable(DETAIL_FORMAT, "", strPrint, pCol())

      Next i

      .EndDoc
      .TableBorder = tbNone

   End With


   Operate = True


BEFORE_EXIT:
   Set mCgrdArray = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function



Private Sub PrintFooter()
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strPrint  As String
Dim strfontsize As String
   strfontsize = mVSP.FontSize
   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.FontSize = G_FONTSIZEBOTTOM
   mVSP.FontBold = G_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUserName
   mVSP.currentX = XX
   mVSP.currentY = yy
   mVSP.FontSize = strfontsize
End Sub





