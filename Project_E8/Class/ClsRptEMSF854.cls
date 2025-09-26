VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSF854"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "ClsRptEMSF854"


Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long

Private mOverleyY As Long
Private Const CONST_FORMAT_TABLE_HEAD2 = "  ^8|^29|^8|^25|^30" & VSP_NEW_LINE '5 cols
Private Const CONST_FORMAT_TABLE_DETAIL2 = ">8|<29|>8|<25|<30" & VSP_NEW_LINE '5 cols
Private Const CONST_FORMAT_TABLE_HEAD = "  ^6|^22|^7|^20|^12|^12|^21" & VSP_NEW_LINE '7 cols
Private Const CONST_FORMAT_TABLE_DETAIL = "^6|<22|>7|<20|>12|>12|<21" & VSP_NEW_LINE '7 cols
Private Const CONST_FORMAT_HEADER_REPORT = "<22|^48|>30" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<22|^56|>22" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 6
Private Const CONST_PART_NAME = 0 ' ชื่อพัสดุ(ช่องรายการ)
Private Const CONST_QUANTITY = 1 ' จำนวน
Private Const CONST_UNIT_NAME = 2 ' หน่วยนับ
Private Const CONST_PRICE = 3 ' ราคาซื้อ หรือได้มา
Private Const CONST_PRICE_MIN = 4 ' ประเมินราคาขั้นต่ำ
Private Const CONST_DOC_DATE = 5 'วันที่เอกสาร


Private Const CONST_FIX_Y_BOTTOM_LINE = 11906.4 '12302.4  'font 12
Private Const CONST_FIX_Y_COMMITTEE = 4060 '3664 '(font 14)   3564(font 12)

 
Private mDocNo As String
Private mDocDate As String

Private mCommitteeMin1 As String
Private mCommitteeMin2 As String
Private mCommitteeMin3 As String
Private mPositionMin1 As String
Private mPositionMin2 As String
Private mPositionMin3 As String

Private mLastYofHeader As Double
Private mblPrintCommittee As Boolean




Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mPara = New Collection
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub ClearParam()
On Error GoTo ErrHandle
    Dim i As Integer
    For i = 1 To mPara.count
        mPara.Remove 1
    Next i
    Set mPara = Nothing
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

  Call ClearParam
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle

   Call mPara.Add(Item, Key)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_CGridArray")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_CGridArray", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_clsReport_CGridArrayIndex")
   Err.Raise gErrhandler.LastErrNo, "PropLet_clsReport_CGridArrayIndex", gErrhandler.LastErrMsg
End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
Dim i As Long
   For i = 1 To mPara.count
      mPara.Remove (i)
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
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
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
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle

   Set mVSP = RHS

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property


Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim i As Long
   
   If mPara("REPORT_CODE") = "EMSF854" Then
      If mblPrintCommittee = True Then  'manual newpage

         For i = 1 To 8
            Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, i, mLastYofHeader, CONST_FIX_Y_BOTTOM_LINE)
         Next i
         mVSP.DrawLine mVSP.MarginLeft, CONST_FIX_Y_BOTTOM_LINE, mVSP.PageWidth - mVSP.MarginRight, CONST_FIX_Y_BOTTOM_LINE

      Else 'auto newpage
         For i = 1 To 8
            Call DrawLineVerticalSpecial(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, i, mLastYofHeader, mVSP.PageHeight - mVSP.MarginBottom)
         Next i
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   

      Call PrintHeaderReport
      Call PrintHeaderTable

   


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub



Private Function preview_report(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim data_pipe As String

Dim in_BUDGET_EQUIP_TYPE As String
Dim in_Org_ID As String
Dim in_DOC_NO As String
Dim in_SERVICE_OPTION As String
Dim in_DISPOSAL_METHOD_ID As String


Dim out_PART_NAME As String
Dim out_QUANTITY As String
Dim out_unit_name As String
Dim out_price As String
Dim out_PRICE_MIN As String
Dim out_DOC_DATE As String
'Dim out_doc_no As String


Dim lng_PART_NAME As Long
Dim lng_QUANTITY As Long
Dim lng_unit_name As Long
Dim lng_price As Long
Dim lng_PRICE_MIN As Long
Dim lng_doc_date As Long
'Dim lng_doc_no As Long

Dim ServiceName As String
Dim blnEOF As Boolean
Dim strprint As String



   preview_report = False

   in_BUDGET_EQUIP_TYPE = Trim$(mPara("BUDGET_EQUIP_TYPE"))
   in_Org_ID = Trim$(mPara("ORG_ID"))
   in_DOC_NO = Trim$(mPara("DOC_NO"))
   in_SERVICE_OPTION = Trim$(mPara("SERVICE_OPTION"))
   in_DISPOSAL_METHOD_ID = Trim$(mPara("DISPOSAL_METHOD_ID"))
   
   
   
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
   
   

   
   ServiceName = "E8_GetPartBefDisposal"
   If Not CallService(gSaSc, ServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   

   mDocDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   mDocNo = mPara("DOC_NO")
   
   mCommitteeMin1 = Trim$(SASDGetValue(gSaSc, rcode, "COMMITTEE_MIN1"))
   mCommitteeMin2 = Trim$(SASDGetValue(gSaSc, rcode, "COMMITTEE_MIN2"))
   mCommitteeMin3 = Trim$(SASDGetValue(gSaSc, rcode, "COMMITTEE_MIN3"))
   mPositionMin1 = Trim$(SASDGetValue(gSaSc, rcode, "POSITION_MIN1"))
   mPositionMin2 = Trim$(SASDGetValue(gSaSc, rcode, "POSITION_MIN2"))
   mPositionMin3 = Trim$(SASDGetValue(gSaSc, rcode, "POSITION_MIN3"))
   

   lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   ReDim pData(CONST_COL_COUNT - 1) As String

   lng_doc_date = 1
   lng_PART_NAME = 1
   lng_price = 1
   lng_PRICE_MIN = 1
   lng_QUANTITY = 1
   lng_unit_name = 1
   
   
   
   
   Call SET_FormatPage
   
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 12
   mVSP.FontBold = G_FONTBOLDDETAIL

   If mPara("REPORT_CODE") = "EMSF854" Then
      mVSP.TableBorder = tbNone
   Else
      mVSP.TableBorder = tbAll
   End If

   For i = 1 To lngRowCount
   
      out_PART_NAME = SASDGetValue_Array(gSaSc, rcode, "PART_NAME", i - 1)
      out_QUANTITY = SASDGetValue_Array(gSaSc, rcode, "QUANTITY", i - 1)
      out_unit_name = SASDGetValue_Array(gSaSc, rcode, "UNIT_NAME", i - 1)
      out_price = SASDGetValue_Array(gSaSc, rcode, "UNIT_PRICE", i - 1)
      out_PRICE_MIN = SASDGetValue_Array(gSaSc, rcode, "PRICE_MIN", i - 1)
      
      'Format data
      pData(CONST_PART_NAME) = out_PART_NAME
      pData(CONST_QUANTITY) = Format_Number(out_QUANTITY, 0)
      pData(CONST_UNIT_NAME) = out_unit_name
      
      pData(CONST_PRICE) = Format_Number(out_price)
      pData(CONST_PRICE_MIN) = Format_Number(out_PRICE_MIN)
      
      
      If mPara("REPORT_CODE") = "EMSF854" Then
         'strPrint = i & "|" & pData(CONST_PART_NAME) & "|" & pData(CONST_QUANTITY) & "|" & pData(CONST_UNIT_NAME) & "|" & pData(CONST_PRICE) & "|" & pData(CONST_PRICE_MIN) & "|" 'Splerk modify 09/07/2004
         strprint = i & "|" & pData(CONST_PART_NAME) & "|" & pData(CONST_QUANTITY) & "|" & pData(CONST_UNIT_NAME) & "|" & pData(CONST_PRICE) & "|" & pData(CONST_PRICE_MIN) & "|"
         Call PrintDetail(strprint, CONST_FORMAT_TABLE_DETAIL)
      Else
         strprint = i & "|" & pData(CONST_PART_NAME) & "|" & pData(CONST_QUANTITY) & "|" & pData(CONST_UNIT_NAME) & "|"
         Call PrintDetail(strprint, CONST_FORMAT_TABLE_DETAIL2)
      End If
      
      
      
   Next i
   
   If mPara("REPORT_CODE") = "EMSF854" Then
      
      PrintCommittee
      
   End If
   
   
   mVSP.EndDoc
      Call PrintOverlayPageNo(mVSP, , mOverleyY)
   mblPrintCommittee = False
   
   preview_report = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   Err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Function DateYMD2LongThaiDate(pDateYYYYMMDD As String) As String
On Error GoTo ErrHandle
Dim strTemp() As String
Dim strDate As String

   strTemp() = Split(ThaiLongDate(mDocDate), Space$(1))
   If UBound(strTemp()) > 0 Then
      strDate = "วันที่ " & strTemp(0) & " เดือน " & strTemp(1) & " พ.ศ. " & strTemp(2)
   End If
   
   DateYMD2LongThaiDate = strDate
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DateYMD2LongThaiDate")
   Err.Raise gErrhandler.LastErrNo, "DateYMD2LongThaiDate", gErrhandler.LastErrMsg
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

   If mPara("REPORT_CODE") = "EMSF854" Then
      sCaption1 = "|บัญชีประเมินราคาขั้นต่ำ|"
      sCaption2 = "|ตามประกาศขายทอดตลาดที่" & Space$(2) & mDocNo & "|"
      sCaption3 = "|ลง" & DateYMD2LongThaiDate(mDocDate) & "|วันที่พิมพ์ :" & Space$(2) & Left$(mPara("DATETIME"), 16) & ""
   Else
      sCaption1 = "|บัญชีแนบท้ายประกาศขายทอดตลาดที่" & Space$(2) & mDocNo & "|"
      sCaption2 = "|ลง" & DateYMD2LongThaiDate(mDocDate) & "|วันที่พิมพ์ :" & Space$(2) & Left$(mPara("DATETIME"), 16) & ""
   End If
   

With mVSP
      
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP  ' 16
      .FontBold = G_FONTBOLDTOP
      .TableBorder = tbNone
     
      If mPara("REPORT_CODE") = "EMSF854" Then
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption1, mCol, , , , , False, True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable
       
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption2, mCol, , , , , False, True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 1)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 1)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable
      
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption3, mCol, , , , , , True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 1)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 1)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable
      Else
         .StartTable
            Call .AddTable(CONST_FORMAT_HEADER_REPORT2, "", sCaption1, mCol, , , , , False, True)
            Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
            Call .TableCell(12, tcFontSize, 1, 3)
            Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
         .EndTable
          
         .StartTable
            Call .AddTable(CONST_FORMAT_HEADER_REPORT2, "", sCaption2, mCol, , , , , False, True)
            Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
            Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
            Call .TableCell(12, tcFontSize, 1, 1)
            Call .TableCell(12, tcFontSize, 1, 3)
            Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 1)
            Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
         .EndTable
      End If
     
         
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
Dim lngLineSpacing As Long

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   
   lngstartY = .currentY
   lngLineSpacing = .LineSpacing
   
   .FontName = G_FONTNAMEHEADER
   .FontSize = 12 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
       
   .TableBorder = tbColumns
   


   If mPara("REPORT_CODE") = "EMSF854" Then
      .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'top
      
      sCaption = "ลำดับ|รายการ|จำนวน|หน่วยนับ|ราคาซื้อ|ราคาประเมิน|หมายเหตุ"
      Call .AddTable(CONST_FORMAT_TABLE_HEAD, " ", sCaption, mCol, , , , , , True)
      sCaption = "ที่||||หรือได้มา|ขั้นต่ำ|"
      Call .AddTable(CONST_FORMAT_TABLE_HEAD, " ", sCaption, mCol, , , , , , True)
   Else
      .FreeLine
      lngstartY = .currentY
      .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'top
      
      sCaption = "ลำดับที่|รายการ|จำนวน|หน่วยนับ|หมายเหตุ"
      Call .AddTable(CONST_FORMAT_TABLE_HEAD2, " ", sCaption, mCol, , , , , , True)
   End If
   
   

   .DrawLine mVSP.MarginLeft, lngstartY, mVSP.MarginLeft, mVSP.currentY 'left
   .DrawLine mVSP.PageWidth - mVSP.MarginRight, lngstartY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'right
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'bottom
   
   .LineSpacing = lngLineSpacing
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder

   mLastYofHeader = .currentY
   
End With



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

Private Sub SET_FormatPage()
On Error GoTo ErrHandle

   With mVSP
      .PaperSize = pprA4
      .Orientation = orPortrait
   
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 500 'G_MARGINLEFT
      .MarginRight = 500 'G_MARGINRIGHT

      .TableBorder = tbNone
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_FORMATPAGE")
   Err.Raise gErrhandler.LastErrNo, "SET_FORMATPAGE", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail(ByVal pStrPrint As String, ByVal pStrFormat As String)
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings


   With mVSP
   
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
   If mPara("REPORT_CODE") = "EMSF854" Then
      Call .AddTable_MAdj(pStrFormat, pStrPrint, mCol, "0|0|0|0.86|0|0|0")
   Else
      Call .AddTable_MAdj(pStrFormat, pStrPrint, mCol, "0|0|0|0.86|0")
   End If
      
'*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
      
   End With
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintCommittee()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

Dim strPrint1 As String
Dim strPrint2 As String
Dim strPrint3 As String
Dim strPrint4 As String
Dim strPrint5 As String
Dim strPrint6 As String
Dim strPrint7 As String
Dim strPrint8 As String
Dim strPrint9 As String


Dim strFormat1 As String
Dim strFormat2 As String
Dim strFormat3 As String
Dim strFormat4 As String



   With mVSP
   
  
   
   If .currentY + CONST_FIX_Y_COMMITTEE > .PageHeight - .MarginBottom Then
      .NewPage
   End If
   
   mblPrintCommittee = True
   
   
 
   
   .currentY = .PageHeight - .MarginBottom - CONST_FIX_Y_COMMITTEE
   
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 14 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
      
   
   strFormat1 = ">38|<30|<32" & VSP_NEW_LINE
   strPrint1 = "|คณะกรรมการประเมินราคาขั้นต่ำ|"
   
   strFormat2 = ">38|^30|<32" & VSP_NEW_LINE
   strPrint2 = "ลงชื่อ|" & String$(48, ".") & "|ประธานกรรมการประเมินราคาขั้นต่ำ"
   strPrint3 = "ลงชื่อ|" & String$(48, ".") & "|กรรมการ"
   
   strFormat3 = ">36|<1|^30|<1|<32" & VSP_NEW_LINE
   strPrint4 = "|(|" & mCommitteeMin1 & "|)|"
   strPrint5 = "|(|" & mCommitteeMin2 & "|)|"
   strPrint6 = "|(|" & mCommitteeMin3 & "|)|"
   
   strFormat4 = ">38|^30|32" & VSP_NEW_LINE
   strPrint7 = "ตำแหน่ง|" & mPositionMin1 & "|"
   strPrint8 = "ตำแหน่ง|" & mPositionMin2 & "|"
   strPrint9 = "ตำแหน่ง|" & mPositionMin3 & "|"
   

   Call .AddTable(strFormat1, " ", strPrint1, mCol, , , , , , True)
   
   Call .AddTable(strFormat2, " ", strPrint2, mCol, , , , , , True)
   Call .AddTable(strFormat3, " ", strPrint4, mCol, , , , , , True)
   Call .AddTable(strFormat4, " ", strPrint7, mCol, , , , , , True)
   
'   .FreeLine
   
   Call .AddTable(strFormat2, " ", strPrint3, mCol, , , , , , True)
   Call .AddTable(strFormat3, " ", strPrint5, mCol, , , , , , True)
   Call .AddTable(strFormat4, " ", strPrint8, mCol, , , , , , True)

'   .FreeLine

   Call .AddTable(strFormat2, " ", strPrint3, mCol, , , , , , True)
   Call .AddTable(strFormat3, " ", strPrint6, mCol, , , , , , True)
   Call .AddTable(strFormat4, " ", strPrint9, mCol, , , , , , True)

      
'*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
      
   End With
   
   
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCommittee")
   Err.Raise gErrhandler.LastErrNo, "PrintCommittee", gErrhandler.LastErrMsg
End Sub







