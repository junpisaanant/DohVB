VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF168"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSF128"
Private Const SCREEN_ID = "EMSF128"
Private Const TITLE_NAME = "เลขที่ใบสั่งซื้อ"
Private Const C_ORIENTATION = orPortrait

Private Const FORMAT_HEADER As String = "<13|<65|>22;"
Private Const FORMAT_COLUMN_HEADER  As String = "^7|^10|^10|^43|^30;"
Private Const FORMAT_COLUMN_HEADER2  As String = "^7|^10|^10|^43|^13|^17;"
Private Const FORMAT_COLUMN_DETAIL  As String = "^7|^10|^10|<43|>13|>17;"

Private Enum Header
   INSUR_PURC_ID = 0
   doc_no
   DOC_DATE
   INSUR_COP_CODE
   Insur_Cop_Name
   Budget_EQ_Type
   Upd_Equip_Status
   Remark
   EFF_DATE
   Exp_Date
   Create_User
   Create_DateTime
   Update_User
   Update_DateTime
   INSUR_COP_ADDR
   count
End Enum

Private Enum detail
   ORDER_NO = 0
   Quantity
   Insur_EQ_Cnt
   Unit_Name
   Rent_name
   Insur_Price_Name
   Insur_Price
   TOTAL_PRICE
   Insur_Purc_D_ID
   EQ_Code
   EQ_Name
   Rent_Code
   Insur_Price_Code
   Insur_Type
   count
End Enum


Private mCgrdArrayHeader As CgrdArray
Private mCgrdArrayDetail As CgrdArray

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private m_strHdrTables(5) As String
Private m_strFormats(5) As String
Private OldOrg_ID As String
Private OldOrg_NAME As String
Private Image_pic As Image
Private mPic_width As String
Private mPic_height As String
Dim Rowcount As Long
Dim rcode As Long
Dim pData() As String
Dim strPrint As String
Dim pDataReturn() As String
Dim mStartYHeader As Double
Dim mLastYofPage As Double
Dim yyResult As String
Dim mmResult As String
Private mOverlayY As Double
Private sumUnit As Long
Private sumPrice As Double
Private tmpY As Double
Private tmpY2 As Double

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
   'Set mCgrdArray = Nothing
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

Public Property Set clsReport_CGridArrayHeader(RHS As CgrdArray)
   Set mCgrdArrayHeader = RHS
End Property

Public Property Set clsReport_CGridArray(RHS As CgrdArray)
   Set mCgrdArrayDetail = RHS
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
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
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

   Set mCgrdArrayDetail = frmEMSS168.gDetail
   Set mCgrdArrayHeader = frmEMSS168.gHeader
   Call PrintDetail
      Previews = True
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function


Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim pCol() As Long
Dim i As Long
    For i = 1 To 6
       Call DrawLineVerticalSpecial(mVSP, pCol, FORMAT_COLUMN_HEADER, i, tmpY, mVSP.currentY)
    Next i
    Call DrawLineVerticalSpecial(mVSP, pCol, FORMAT_COLUMN_HEADER2, 6, tmpY2, mVSP.currentY)
   
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   Dim pCol() As Long
   
   strDate = Left$(GetServerUserDate(True), 16)
   With mVSP
      
      'TextAlign = mVSP.TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      
      ' ======= Default Report Head  ================
      
'      .TableBorder = tbNone
      mOverlayY = .currentY
      .FontSize = G_FONTSIZEDETAIL
      strPrint = TITLE_NAME & "|" & mCgrdArrayHeader(1, Header.doc_no) & "                   วันที่" & mCgrdArrayHeader(1, Header.DOC_DATE) & "|;"
      Call .AddTable(FORMAT_HEADER, "", strPrint, pCol)
      'row 2
      strPrint = "บริษัทประกันภัย|" & mCgrdArrayHeader(1, Header.Insur_Cop_Name) & " " & mCgrdArrayHeader(1, Header.INSUR_COP_ADDR) & "|วันที่พิมพ์  " & strDate & ";"
      Call .AddTable(FORMAT_HEADER, "", strPrint, pCol, , , , , , , True)
      
      .Text = vbNewLine
      .FontSize = G_FONTSIZEDETAIL
      Call PrintHeaderTable
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
   Dim pCol() As Long
   Dim i As Long
   With mVSP
      .TableBorder = tbNone
      tmpY = .currentY
      Call DrawLineHorizonSpecial(mVSP, pCol, FORMAT_COLUMN_HEADER, 1, 5)
      strPrint = "ลำดับที่|จำนวน|หน่วยนับ|รายการ|ราคา"
      Call .AddTable(FORMAT_COLUMN_HEADER, "", strPrint, pCol, , , , , , , True)
      Call DrawLineHorizonSpecial(mVSP, pCol, FORMAT_COLUMN_HEADER, 5, 5)
      strPrint = "||||หน่วยละ|รวม"
      tmpY2 = .currentY
      Call .AddTable(FORMAT_COLUMN_HEADER2, "", strPrint, pCol, , , , , , , True)
      Call DrawLineHorizonSpecial(mVSP, pCol, FORMAT_COLUMN_HEADER, 1, 5)
      
   End With
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub



Private Sub PrintDetail()
On Error GoTo ErrHandle
Dim pic As IPictureDisp
Dim i As Long
Dim strPrint As String
Dim pCol() As Long
Dim errcode As Long
Dim strFormat As String
Dim strFormat2 As String
Dim strFormat3 As String
Dim strFormat4 As String
Dim strtype As String
Dim curY As Double
Dim CurY2 As Double

   With mVSP
    .Orientation = C_ORIENTATION
    .MarginTop = G_MARGINTOP
    .MarginBottom = 400
    .MarginLeft = G_MARGINLEFT
    .MarginRight = G_MARGINRIGHT
    
    m_PWidth = mVSP.PageWidth
    m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
    
    .FontName = G_FONTNAMEDETAIL
    .StartDoc

       .FontName = G_FONTNAMEDETAIL
       .FontSize = G_FONTSIZEDETAIL
       .FontBold = G_FONTBOLDDETAIL
       .TableBorder = tbBottom
       
       sumUnit = 0
       sumPrice = 0
       For i = 1 To mCgrdArrayDetail.ItemCount

          strPrint = i & "|" & mCgrdArrayDetail(i, detail.Quantity) & "|" & _
                    mCgrdArrayDetail(i, detail.Unit_Name) & "|" & _
                    mCgrdArrayDetail(i, detail.Rent_name) & "|" & _
                    Format_Number(mCgrdArrayDetail(i, detail.Insur_Price)) & "|" & _
                    Format_Number(mCgrdArrayDetail(i, detail.TOTAL_PRICE)) & ";"
          Call .AddTable(FORMAT_COLUMN_DETAIL, "", strPrint, pCol, , , , , True)
          sumUnit = sumUnit + mCgrdArrayDetail(i, detail.Quantity)
          sumPrice = sumPrice + mCgrdArrayDetail(i, detail.TOTAL_PRICE)
       Next i
       strPrint = "รวม|" & sumUnit & "||||" & Format_Number(sumPrice)
       Call .AddTable(FORMAT_COLUMN_DETAIL, "", strPrint, pCol, , , , , True)
    .EndDoc
    Call PrintOverlayPageNo(mVSP, , mOverlayY)
  End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

