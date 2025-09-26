VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR407"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSR407"
Private Const REPORT_NAME As String = "รายงานเครื่องจักรกลที่ครบกำหนดซ่อมบำรุง"
Private Const SCREEN_ID As String = "EMSR407"

Private Const CONST_FORMAT_HEADER = "^10|^17|^20|^25|^14|^14" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = ">10|<17|<20|<25|>14|>14" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT = "<25|^50|>25" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<30|^35|>35" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT = "<13|<87" & VSP_NEW_LINE

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean

Private curY As Double
Private mAGrd As CGrdArray
Private mCol() As Long

Private mBudgetEquipTypeDesc As String

Private lngStartCurrentX As Double
Private lngStartCurrentY As Double

Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean

Private Const C_COLUMN = 13
Private Const DOH_ID = 0
Private Const DOH_NO = 1
Private Const EQUIP_NAME = 2
Private Const EQ_SYSTEM_ID = 3
Private Const EQ_SYSTEM_CODE = 4
Private Const EQ_SYSTEM_NAME = 5
Private Const NEXT_METER = 6
Private Const METER_LAST_T = 7
Private Const METER_LAST_D = 8
Private Const ORG_ID_RENT = 9
Private Const ORG_CODE_SCODE_RENT = 10
Private Const ORG_ID_OWNER = 11
Private Const ORG_CODE_SCODE_OWNER = 12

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

   lngFSize = .fontSize
   blnFBold = .fontBold
   tblBorder = .TableBorder
'
   .TableBorder = tbNone
   .fontSize = 12 'G_FONTSIZEHEADER  '14
   .FontName = G_FONTNAMEHEADER
   .fontBold = G_FONTBOLDHEADER
   
   sCaption1 = ""
   If Trim(mParam("ORG_FULLCODE_TO")) = "" Or Trim(mParam("ORG_FULLCODE_TO")) = gConstOrgAddressFormat Then
      sCaption1 = "ศูนย์เครื่องจักรกล|" & mParam("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_FROM") & VSP_NEW_LINE
   Else
      sCaption1 = "ศูนย์เครื่องจักรกล|" & mParam("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_FROM") & "  ถึง " & mParam("ORG_FULLCODE_TO") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_TO") & VSP_NEW_LINE
   End If
   Call .AddTable(CONST_FORMAT_CONDITION_REPORT, "", sCaption1, mCol, , , , , , True)

   If mParam("EQ_TYPE_CODE_FROM") <> "" Then
      If mParam("EQ_TYPE_CODE_TO") <> "" Then
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักรกล : " & mParam("EQ_TYPE_CODE_FROM") & "  " & mParam("EQ_TYPE_NAME_FROM") & " ถึง " & mParam("EQ_TYPE_CODE_TO") & "  " & mParam("EQ_TYPE_NAME_TO"), mCol, , , , , , True)
      Else
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักรกล : " & mParam("EQ_TYPE_CODE_FROM") & "  " & mParam("EQ_TYPE_NAME_FROM"), mCol, , , , , , True)
      End If
   End If
   
   If Len(mParam("SRH_SCROPE")) > 0 Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|ชนิดเครื่องจักร " & ChangeMachine(val(mParam("SP_ID")), val(mParam("SRH_SCROPE"))) & "|" & VSP_NEW_LINE, mCol, , , , , , True)
   End If
   

   .fontSize = lngFSize
   .fontBold = blnFBold
   .TableBorder = tblBorder

End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderCondition")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderCondition", gErrhandler.LastErrMsg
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
   fz = mVSP.fontSize
   fb = mVSP.fontBold
   mb = mVSP.MarginBottom
   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.fontSize = G_FONTSIZEBOTTOM
   mVSP.fontBold = G_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 300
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
   mVSP.fontSize = fz
   mVSP.fontBold = fb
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
Dim sCaption3 As String, sCaption4 As String
Dim sCaption5 As String
Dim sHeader As String


'   sCaption1 = "|" & REPORT_NAME & "|หน้าที่" & space$(2) & mVSP.CurrentPage & ";"
   sCaption1 = "|" & REPORT_NAME & "|" & VSP_NEW_LINE
   sCaption2 = mBudgetEquipTypeDesc & "||วันที่พิมพ์ :" & space$(2) & Left$(mParam("DATETIME"), 16) & VSP_NEW_LINE
   

With mVSP
      
      lngFSize = .fontSize
      blnFBold = .fontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMETOP
      .fontSize = G_FONTSIZETOP  ' 16
      .fontBold = G_FONTBOLDTOP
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
     
         
     .fontSize = lngFSize
     .fontBold = blnFBold
     .TableBorder = tblBorder

End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim tmpstr As String
   fb = mVSP.fontBold
   fz = mVSP.fontSize
   tb = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   mVSP.fontSize = 12
   mVSP.fontBold = False
   
   tmpstr = "ลำดับที่|หมายเลขเครื่องจักรกล|รายละเอียดเครื่องจักรกล|ระบบที่ครบกำหนด|กำหนดบริการ|มิเตอร์ปัจจุบัน" & VSP_NEW_LINE
   Call mVSP.AddTable(CONST_FORMAT_HEADER, "", tmpstr, mCol(), , , , , , True)
   curY = mVSP.currentY
      
   mVSP.fontBold = fb
   mVSP.fontSize = fz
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
Dim IN_EQ_TYPE_CODE_FROM As String
Dim IN_EQ_TYPE_CODE_TO As String
Dim in_ORG_FULLCODE_FROM As String
Dim in_ORG_FULLCODE_TO As String
   GetData = False
   
   in_ORG_FULLCODE_FROM = Trim$(mParam("ORG_FULLCODE_FROM"))
   in_ORG_FULLCODE_TO = Trim$(mParam("ORG_FULLCODE_TO"))
   IN_EQ_TYPE_CODE_FROM = Trim$(mParam("EQ_TYPE_CODE_FROM"))
   IN_EQ_TYPE_CODE_TO = Trim$(mParam("EQ_TYPE_CODE_TO"))
   in_ORG_FULLCODE_FROM = Replace(in_ORG_FULLCODE_FROM, "-", "")
   in_ORG_FULLCODE_TO = Replace(in_ORG_FULLCODE_TO, "-", "")
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SP_ID", mParam("SP_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SRH_SCROPE", mParam("SRH_SCROPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "R") Then GoTo BEFORE_EXIT
   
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
   If Not CallService(gSASc, "E4_SrhRepairSchedule", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If Not SASDShow_Return_List(gSASc, rcode, , , True) Then GoTo BEFORE_EXIT
   RecordCount = val(gSASc.SASDGetValue(rcode, ROW_COUNT))
   If RecordCount > 0 Then
      ReDim pData(0 To C_COLUMN - 1)
   End If
   For i = 0 To RecordCount - 1
      Call GetData_Record_Array(gSASc, rcode, pData, i)
      Call mAGrd.Add(pData)
   Next i
   
   GetData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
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

Private Function Preview_Report(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim RecordCount As Long
Dim tmpstr As String
Dim i As Long

   
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.fontSize = 12
   mVSP.fontBold = G_FONTBOLDDETAIL

   mVSP.TableBorder = tbNone
   
  
   For i = 1 To mAGrd.ItemCount
      tmpstr = aPipe(i) & aPipe(Format_Machine(mAGrd.data(i, DOH_NO))) & _
            aPipe(mAGrd.data(i, EQUIP_NAME)) & aPipe(mAGrd.data(i, EQ_SYSTEM_NAME))
      tmpstr = tmpstr & aPipe(mAGrd.data(i, NEXT_METER)) & _
            FormatMeter(mAGrd.data(i, METER_LAST_T), mAGrd.data(i, METER_LAST_D)) & VSP_NEW_LINE
            
      Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_DETAIL, tmpstr, mVSP.PageHeight - (mVSP.MarginBottom + 300))
            
      Call mVSP.AddTable(CONST_FORMAT_DETAIL, "", tmpstr, mCol(), , , , , , True)
      
   Next i
   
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

Private Function ChangeMachine(pType As Long, pValue As Long) As String
On Error GoTo ErrHandle

   If pType = 1 Then
      ChangeMachine = "เครื่องจักรมีมิเตอร์ " & pValue & " ช.ม."
   ElseIf pType = 2 Then
      ChangeMachine = "เครื่องจักรขนาดเล็ก " & pValue & " วัน"
   ElseIf pType = 3 Then
      ChangeMachine = "ยานพาหนะ " & pValue & " กม."
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeMachine")
   err.Raise gErrhandler.LastErrNo, "ChangeMachine", gErrhandler.LastErrMsg
End Function
