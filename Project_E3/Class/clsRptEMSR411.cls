VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR411"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSR411"
Private Const REPORT_NAME As String = "สรุปจำนวนเครื่องจักรกลที่เข้าซ่อม / ซ่อมเสร็จ"
Private Const SCREEN_ID As String = "EMSR411"

Private Const CONST_FORMAT_HEADER = "^20|^20|^20|^20|^20" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "<20|>20|>20|>20|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_TOTAL = " >20|>20|>20|>20|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<30|^35|>35" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT = "<13|<87" & VSP_NEW_LINE

Private mBudgetEquipTypeDesc As String


Private lngStartCurrentX As Double
Private lngStartCurrentY As Double

Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean

Private curY As Double
Private mAGrd As CGrdArray
Private mCol() As Long

Private Const C_COLUMN = 5
Private Const EQ_TYPE_CODE = 0
Private Const EQ_TYPE_NAME = 1
Private Const AMOUNT_BEFORE = 2
Private Const AMOUNT_THIS = 3
Private Const AMOUNT_THIS_FINISH = 4

Private mblLastPage As Boolean



Private Sub Class_Initialize()
On Error GoTo ErrHandle

   mblnPrintHeader = True
   mblnNewPage = True
   Set mAGrd = New CGrdArray
   Call mAGrd.init(C_COLUMN)
   
   mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Set mAGrd = Nothing
   Exit Sub

ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub


Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Property Set clsReport_CGridArray(RHS As CGrdArray)
End Property

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle
    Call mParam.Add(Item, Key)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
End Function

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg

End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg

End Function






Private Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Previews = Preview_Report(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Preview_Report(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg

End Function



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
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   
   
   If mblLastPage = True Then
      mVSP.CancelPrintFile = False
   Else
      mVSP.CancelPrintFile = True
   End If
   
   Call PrintFooter
   
   mVSP.CancelPrintFile = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub


Private Sub mVSP_NewPage()
On Error GoTo ErrHandle


   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   Else
      lngStartCurrentX = mVSP.currentX
      lngStartCurrentY = mVSP.currentY

   End If

   mVSP.currentX = lngStartCurrentX
   mVSP.currentY = lngStartCurrentY

   If Not mCancelPrintHeaderReport Then
      Call PrintHeaderReport
      Call PrintHeaderCondition
   End If

   If Not mCancelPrintHeaderTable Then
      Call PrintHeaderTable
'      Call PrintFooter
   End If

   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub
Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pcol() As Long
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim mb As Long
Dim strprint  As String
   tb = mVSP.TableBorder
   fz = mVSP.FontSize
   fb = mVSP.FontBold
   mb = mVSP.MarginBottom
   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.FontSize = G_FONTSIZEBOTTOM
   mVSP.FontBold = G_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 100
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.currentX = XX
   mVSP.currentY = yy

   mVSP.MarginBottom = mb
   mVSP.TableBorder = tb
   mVSP.FontSize = fz
   mVSP.FontBold = fb
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderReport()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String



'   sCaption1 = "|" & REPORT_NAME & "|หน้าที่" & space$(2) & mVSP.CurrentPage & ";"
   sCaption1 = "|" & REPORT_NAME & "|" & VSP_NEW_LINE
   If Len(mParam("DATE_FROM")) > 0 And Len(mParam("DATE_TO")) > 0 Then
      sCaption2 = mBudgetEquipTypeDesc & "|วันที่" & space$(2) & mParam("DATE_FROM") & space$(2) & "ถึง" & space$(2) & mParam("DATE_TO") & "|วันที่พิมพ์ :" & space$(2) & Left$(mParam("DATETIME"), 16) & VSP_NEW_LINE
   Else
      sCaption2 = mBudgetEquipTypeDesc & "||วันที่พิมพ์ :" & space$(2) & Left$(mParam("DATETIME"), 16) & VSP_NEW_LINE
   End If

With mVSP
      
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP  ' 16
      .FontBold = G_FONTBOLDTOP
      .TableBorder = tbNone
     
     
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT, "", sCaption1, mCol, , , , , , True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable
       
      .StartTable
         Call .AddTable(CONST_FORMAT_HEADER_REPORT2, "", sCaption2, mCol, , , , , , True)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 1)
         Call .TableCell(G_FONTBOLDPAGEDATE, tcFontBold, 1, 3)
         Call .TableCell(12, tcFontSize, 1, 1)
         Call .TableCell(12, tcFontSize, 1, 3)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 1)
         Call .TableCell(G_FONTNAMEPAGEDATE, tcFontName, 1, 3)
      .EndTable
     
         
     .FontSize = lngFSize
     .FontBold = blnFBold
     .TableBorder = tblBorder

End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub

Private Function PrintTextCondition(blPrintTextCondition As Boolean) As String
On Error GoTo ErrHandle

   
   If blPrintTextCondition = False Then
      PrintTextCondition = "เงื่อนไข : "
      blPrintTextCondition = True
   Else
      PrintTextCondition = ""
   End If
   

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTextCondition")
   err.Raise gErrhandler.LastErrNo, "PrintTextCondition", gErrhandler.LastErrMsg
End Function

Private Sub PrintHeaderCondition()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String, sCaption2 As String, sCaption3 As String

Dim blPrintCondition As Boolean 'Flag Print "เงื่อนไข"
Dim sCondition As String

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
'
   .TableBorder = tbNone
   .FontSize = 12 'G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   .FontBold = G_FONTBOLDHEADER
   
   sCaption1 = ""
   If Trim(mParam("ORG_FULLCODE_TO")) = "" Or Trim(mParam("ORG_FULLCODE_TO")) = gConstOrgAddressFormat Then
      sCaption1 = "ศูนย์เครื่องจักรกล|" & mParam("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_FROM") & VSP_NEW_LINE
   Else
      sCaption1 = "ศูนย์เครื่องจักรกล|" & mParam("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_FROM") & vbCrLf & "  ถึง " & mParam("ORG_FULLCODE_TO") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_TO") & VSP_NEW_LINE
   End If
      
   Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)
   If mParam("EQ_TYPE_CODE_FROM") <> "" Then
      If mParam("EQ_TYPE_CODE_TO") <> "" Then
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักรกล : " & mParam("EQ_TYPE_CODE_FROM") & "  " & mParam("EQ_TYPE_NAME_FROM") & " ถึง " & mParam("EQ_TYPE_CODE_TO") & "  " & mParam("EQ_TYPE_NAME_TO"), mCol, , , , , , True)
      Else
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักรกล : " & mParam("EQ_TYPE_CODE_FROM") & "  " & mParam("EQ_TYPE_NAME_FROM"), mCol, , , , , , True)
      End If
   End If

  

   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder

End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderCondition")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderCondition", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim tmpstr As String
   fb = mVSP.FontBold
   fz = mVSP.FontSize
   tb = mVSP.TableBorder
   
   mVSP.TableBorder = tbColumns
   mVSP.FontSize = 12
   mVSP.FontBold = False

   curY = mVSP.currentY
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.PageWidth - mVSP.MarginRight, curY)  'เส้นปิดบน
   
   tmpstr = "ประเภทเครื่องจักรกล|จำนวนเครื่องจักรกล|จำนวนเครื่องจักรกล|จำนวนเครื่องจักรกล|จำนวนเครื่องจักรกล" & VSP_NEW_LINE
   Call mVSP.AddTable(CONST_FORMAT_HEADER, "", tmpstr, mCol(), , , , , , True)
   
   tmpstr = "|ที่ยังซ่อมไม่เสร็จก่อนหน้า|ที่เข้าซ่อมเดือนนี้|ที่ซ่อมเสร็จในเดือนนี้|ที่ค้างซ่อม" & VSP_NEW_LINE
   Call mVSP.AddTable(CONST_FORMAT_HEADER, "", tmpstr, mCol(), , , , , , True)
   
   Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิดล่าง
   Call mVSP.DrawLine(mVSP.MarginLeft, curY, mVSP.MarginLeft, mVSP.currentY)  'ปิดซ้าย
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, curY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY)  'ปิดขวา
   
   curY = mVSP.currentY

   mVSP.FontBold = fb
   mVSP.FontSize = fz
   mVSP.TableBorder = tb

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeadTable", gErrhandler.LastErrMsg
End Sub

Private Function GetData(Optional errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RecordCount As Long
Dim i As Long
Dim pData() As String
Dim strprint As String

Dim in_ORG_FULLCODE_FROM As String
Dim in_ORG_FULLCODE_TO As String
Dim IN_EQ_TYPE_CODE_FROM As String
Dim IN_EQ_TYPE_CODE_TO As String
Dim in_REPAIR_TYPE_ID As String

Dim out_EQ_TYPE_CODE As String
Dim out_EQ_TYPE_NAME As String
Dim out_AMOUNT_BEFORE As String
Dim out_AMOUNT_THIS As String
Dim out_AMOUNT_THIS_FINISH As String

Dim lng_EQ_TYPE_CODE As Long
Dim lng_EQ_TYPE_NAME As Long
Dim lng_AMOUNT_BEFORE As Long
Dim lng_AMOUNT_THIS As Long
Dim lng_AMOUNT_THIS_FINISH As Long

Dim blnEOF As Boolean

   GetData = False
   
   in_ORG_FULLCODE_FROM = Trim$(mParam("ORG_FULLCODE_FROM"))
   in_ORG_FULLCODE_TO = Trim$(mParam("ORG_FULLCODE_TO"))
   IN_EQ_TYPE_CODE_FROM = Trim$(mParam("EQ_TYPE_CODE_FROM"))
   IN_EQ_TYPE_CODE_TO = Trim$(mParam("EQ_TYPE_CODE_TO"))
   in_REPAIR_TYPE_ID = Trim$(mParam("REPAIR_TYPE_ID"))
   
   in_ORG_FULLCODE_FROM = Replace(in_ORG_FULLCODE_FROM, "-", "")
   in_ORG_FULLCODE_TO = Replace(in_ORG_FULLCODE_TO, "-", "")
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   
   If in_ORG_FULLCODE_FROM <> "" And Trim$(mParam("ORG_FULLCODE_FROM")) <> gConstOrgAddressFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_FROM", in_ORG_FULLCODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If in_ORG_FULLCODE_TO <> "" And Trim$(mParam("ORG_FULLCODE_TO")) <> gConstOrgAddressFormat Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_TO", in_ORG_FULLCODE_TO) Then GoTo BEFORE_EXIT
   End If
      If IN_EQ_TYPE_CODE_FROM <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_FROM", IN_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If IN_EQ_TYPE_CODE_TO <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", IN_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(mParam("DATE_FROM")) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DATE_FROM", DateDMY2YMD(mParam("DATE_FROM"))) Then GoTo BEFORE_EXIT
   End If
   If Trim$(mParam("DATE_TO")) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DATE_TO", DateDMY2YMD(mParam("DATE_TO"))) Then GoTo BEFORE_EXIT
   ElseIf Trim$(mParam("DATE_FROM")) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DATE_TO", DateDMY2YMD(mParam("DATE_FROM"))) Then GoTo BEFORE_EXIT
   End If
   
   If in_REPAIR_TYPE_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REPAIR_TYPE_ID", in_REPAIR_TYPE_ID) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, "E4_RepEMSR411", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   out_EQ_TYPE_CODE = SASDGetValue(gSASc, rcode, "EQ_TYPE_CODE")
   out_EQ_TYPE_NAME = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
   out_AMOUNT_BEFORE = SASDGetValue(gSASc, rcode, "AMOUNT_BEFORE")
   out_AMOUNT_THIS = SASDGetValue(gSASc, rcode, "AMOUNT_THIS")
   out_AMOUNT_THIS_FINISH = SASDGetValue(gSASc, rcode, "AMOUNT_THIS_FINISH")
   
   RecordCount = val(gSASc.SASDGetValue(rcode, ROW_COUNT))
   
   If RecordCount > 0 Then
      ReDim pData(0 To C_COLUMN - 1)
   End If
   
   lng_EQ_TYPE_CODE = 1
   lng_EQ_TYPE_NAME = 1
   lng_AMOUNT_BEFORE = 1
   lng_AMOUNT_THIS = 1
   lng_AMOUNT_THIS_FINISH = 1
   
   For i = 1 To RecordCount
      pData(EQ_TYPE_CODE) = GetParam(out_EQ_TYPE_CODE, lng_EQ_TYPE_CODE, blnEOF)
      pData(EQ_TYPE_NAME) = GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF)
      pData(AMOUNT_BEFORE) = GetParam(out_AMOUNT_BEFORE, lng_AMOUNT_BEFORE, blnEOF)
      pData(AMOUNT_THIS) = GetParam(out_AMOUNT_THIS, lng_AMOUNT_THIS, blnEOF)
      pData(AMOUNT_THIS_FINISH) = GetParam(out_AMOUNT_THIS_FINISH, lng_AMOUNT_THIS_FINISH, blnEOF)
      
      Call mAGrd.Add(pData)
   Next
   
   GetData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Resume
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Preview_Report(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim RecordCount As Long
Dim tmpstr As String
Dim i As Long
Dim pSumBF As Double
Dim pSumT As Double
Dim pSumTF As Double
Dim pSumAmt As Double

   
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
   
   
   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.FontSize = 12
   mVSP.FontBold = G_FONTBOLDDETAIL

   mVSP.TableBorder = tbNone
   
      For i = 1 To mAGrd.ItemCount
      
         tmpstr = mAGrd.data(i, EQ_TYPE_CODE) & " - " & mAGrd.data(i, EQ_TYPE_NAME) & "|"
         tmpstr = tmpstr & Format$(mAGrd.data(i, AMOUNT_BEFORE), "#,##0") & "|"
         tmpstr = tmpstr & Format$(mAGrd.data(i, AMOUNT_THIS), "#,##0") & "|"
         tmpstr = tmpstr & Format$(mAGrd.data(i, AMOUNT_THIS_FINISH), "#,##0") & "|"
         tmpstr = tmpstr & val(Format(mAGrd.data(i, AMOUNT_BEFORE), "#,##0")) + val(Format(mAGrd.data(i, AMOUNT_THIS), "#,##0")) - val(Format(mAGrd.data(i, AMOUNT_THIS_FINISH), "#,##0")) & VSP_NEW_LINE
         pSumBF = pSumBF + val(Format(mAGrd.data(i, AMOUNT_BEFORE), "#,##0"))
         pSumT = pSumT + val(Format(mAGrd.data(i, AMOUNT_THIS), "#,##0"))
         pSumTF = pSumTF + val(Format(mAGrd.data(i, AMOUNT_THIS_FINISH), "#,##0"))
         pSumAmt = pSumAmt + val(Format(mAGrd.data(i, AMOUNT_BEFORE), "#,##0")) + val(Format(mAGrd.data(i, AMOUNT_THIS), "#,##0")) - val(Format(mAGrd.data(i, AMOUNT_THIS_FINISH), "#,##0"))
         
         Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL, tmpstr, mVSP.PageHeight - (mVSP.MarginBottom + 100))
         
         Call mVSP.AddTable(CONST_FORMAT_DETAIL, "", tmpstr, mCol(), , , , , , True)
      Next i
      
      tmpstr = "รวม|" & Format$(pSumBF, "#,##0") & "|" & Format$(pSumT, "#,##0") & "|" & Format(pSumTF, "#,##0") & "|" & Format(pSumAmt, "#,##0") & VSP_NEW_LINE
      Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TOTAL, tmpstr, mVSP.PageHeight - (mVSP.MarginBottom + 100))
      
      Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิด
      Call mVSP.AddTable(CONST_FORMAT_TOTAL, "", tmpstr, mCol(), , , , , , True)
      Call mVSP.DrawLine(mVSP.MarginLeft + mCol(0), mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'เส้นปิด
      
   mblLastPage = True
      
   mVSP.EndDoc
   
   Call PrintOverlayPageNo(mVSP)
   
   Preview_Report = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function


Private Sub SET_FormatPage()
On Error GoTo ErrHandle

   With mVSP
      .PaperSize = pprA4
      .Orientation = orPortrait
      
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      .TableBorder = tbNone
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_FORMATPAGE")
   err.Raise gErrhandler.LastErrNo, "SET_FORMATPAGE", gErrhandler.LastErrMsg
End Sub

Private Function aPipe(aData As Variant, Optional pformat As String) As String
On Error GoTo ErrHandle
Dim pData As String
      If pformat <> "" Then
         pData = Format$(aData, pformat)
      Else
         pData = aData
      End If
      aPipe = pData & "|"
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "aPipe")
   err.Raise gErrhandler.LastErrNo, "aPipe", gErrhandler.LastErrMsg
End Function




