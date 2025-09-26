VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR413"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSR413"
Private Const REPORT_NAME As String = "การเปลี่ยน Component/หมายเลขเครื่องยนต์"
Private Const SCREEN_ID As String = "EMSR413"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean

Private mBudgetEquipTypeDesc As String

Private lngStartCurrentX As Double
Private lngStartCurrentY As Double

Private mCancelPrintHeaderReport  As Boolean
Private mCancelPrintHeaderTable  As Boolean

Private mCol() As Long

Private Type mDataType
   DOH_NO As String
   OWNER_ORG_ID As String
   OWNER_ORG_CODE_SCODE As String
   OWNER_ORG_NAME As String
   in_REPAIR_DATE As String
   DOC_NO As String
   ENGINE_NUM_OLD As String
   ENGINE_NUM_NEW As String
   PART_NAME As String
   MAKE_NAME As String
End Type
Private mReport As mDataType

Private Const C_DOH_NO = 0
Private Const C_OWNER_ORG_ID = 1
Private Const C_OWNER_ORG_CODE_SCODE = 2
Private Const C_OWNER_ORG_NAME = 3
Private Const C_IN_REPAIR_DATE = 4
Private Const C_DOC_NO = 5
Private Const C_ENGINE_NUM_OLD = 6
Private Const C_ENGINE_NUM_NEW = 7
Private Const C_PART_NAME = 8
Private Const C_MAKE_NAME = 9
Private Const C_COLUMN = 10

Private Const CONST_FORMAT_TABLE = "       ^5|^13|^10|^10|^15|^15|^15|^20|^15" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_DETAIL = "^5|^13|^10|^10|<15|<15|<15|<20|<15" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT = "<20|^60|>20" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_REPORT2 = "<30|^35|>35" & VSP_NEW_LINE
Private Const CONST_FORMAT_CONDITION_REPORT = "<9|<91" & VSP_NEW_LINE

Private mblLastPage As Boolean

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True

   mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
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

Private Function Preview_Report(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim pData() As String
   Dim count As Long
   
   Dim in_BUDGET_EQUIP_TYPE As String
   
   Dim in_ORG_FULLCODE_FROM As String
   Dim in_ORG_FULLCODE_TO As String
   Dim IN_EQ_TYPE_CODE_FROM As String
   Dim IN_EQ_TYPE_CODE_TO As String
   Dim in_FLAG_CHANGE_ENGINE_NO As String

   Dim in_DOH_NO As String
   Dim in_DOH_ID As String
   Dim in_date_from As String
   Dim in_date_to As String
   
   Dim out_doh_no As String
   Dim out_OWNER_ORG_ID As String
   Dim out_owner_org_code_scode As String
   Dim out_OWNER_ORG_NAME As String
   Dim out_in_repair_date As String
   Dim out_DOC_NO As String
   Dim out_engine_num_old As String
   Dim out_engine_num_new As String
   Dim out_PART_NAME As String
   Dim out_MAKE_NAME As String

   Dim lng_doh_no As Long
   Dim lng_OWNER_ORG_ID As Long
   Dim lng_owner_org_code_scode As Long
   Dim lng_OWNER_ORG_NAME As Long
   Dim lng_in_repair_date As Long
   Dim lng_DOC_NO As Long
   Dim lng_engine_num_old As Long
   Dim lng_engine_num_new As Long
   Dim lng_PART_NAME As Long
   Dim lng_MAKE_NAME As Long
   Dim out_row_count As String
   
   Dim blnEOF As Boolean
   
   
   Preview_Report = False
   
   in_BUDGET_EQUIP_TYPE = Trim$(mParam("BUDGET_EQUIP_TYPE"))
   in_date_from = DateDMY2YMD(mParam("DATE_FROM"))
   in_date_to = DateDMY2YMD(mParam("DATE_TO"))
   in_DOH_NO = mParam("DOH_NO")
   in_DOH_ID = mParam("DOH_ID")
   in_DOH_NO = Replace(in_DOH_NO, "-", "")
   in_ORG_FULLCODE_FROM = Trim$(mParam("ORG_FULLCODE_FROM"))
   in_FLAG_CHANGE_ENGINE_NO = Trim$(mParam("FLAG_CHANGE_ENGINE_NO"))
   in_ORG_FULLCODE_TO = Trim$(mParam("ORG_FULLCODE_TO"))
   IN_EQ_TYPE_CODE_FROM = Trim$(mParam("EQ_TYPE_CODE_FROM"))
   IN_EQ_TYPE_CODE_TO = Trim$(mParam("EQ_TYPE_CODE_TO"))
   in_ORG_FULLCODE_FROM = Replace(in_ORG_FULLCODE_FROM, "-", "")
   in_ORG_FULLCODE_TO = Replace(in_ORG_FULLCODE_TO, "-", "")
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(in_BUDGET_EQUIP_TYPE)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_date_from)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "DATE_FROM", in_date_from) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_date_to)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "DATE_TO", in_date_to) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(in_DOH_ID)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_ID", in_DOH_ID) Then GoTo BEFORE_EXIT
   End If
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
   If in_DOH_NO <> "" And Trim(mParam("DOH_NO")) <> gConstMachineFormat9 And Trim(mParam("DOH_NO")) <> gConstMachineFormat8 Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", in_DOH_NO) Then GoTo BEFORE_EXIT
   End If
   
   If in_FLAG_CHANGE_ENGINE_NO <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_CHANGE_ENGINE_NO", in_FLAG_CHANGE_ENGINE_NO) Then GoTo BEFORE_EXIT
   End If
   If Not CallService(gSASc, "E4_RepEMSR413", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

      out_doh_no = gSASc.SASDGetValue(rcode, "DOH_NO")
      out_OWNER_ORG_ID = gSASc.SASDGetValue(rcode, "OWNER_ORG_ID")
      out_owner_org_code_scode = gSASc.SASDGetValue(rcode, "ORG_FULLCODE")
      out_OWNER_ORG_NAME = gSASc.SASDGetValue(rcode, "OWNER_ORG_NAME")
      out_in_repair_date = gSASc.SASDGetValue(rcode, "IN_REPAIR_DATE")
      out_DOC_NO = gSASc.SASDGetValue(rcode, "DOC_NO")
      out_engine_num_old = gSASc.SASDGetValue(rcode, "ENGINE_NUM_OLD")
      out_engine_num_new = gSASc.SASDGetValue(rcode, "ENGINE_NUM_NEW")
      out_row_count = val(gSASc.SASDGetValue(rcode, "ROW_COUNT"))
      out_PART_NAME = gSASc.SASDGetValue(rcode, "PART_NAME")
      out_MAKE_NAME = gSASc.SASDGetValue(rcode, "MAKE_NAME")
      ReDim pData(C_COLUMN - 1) As String
      
      Call SET_FormatPage
      mVSP.newlineSymbol = VSP_NEW_LINE
      mVSP.TableSep = VSP_TABLE_SEP
      mVSP.StartDoc
      mVSP.FontName = G_FONTNAMEDETAIL
      mVSP.FontSize = 10
      mVSP.FontBold = G_FONTBOLDDETAIL
      
      
      lng_doh_no = 1
      lng_OWNER_ORG_ID = 1
      lng_owner_org_code_scode = 1
      lng_OWNER_ORG_NAME = 1
      lng_in_repair_date = 1
      lng_DOC_NO = 1
      lng_engine_num_old = 1
      lng_engine_num_new = 1
      lng_PART_NAME = 1
      lng_MAKE_NAME = 1
      
      For count = 1 To out_row_count
         pData(C_DOH_NO) = GetParam(out_doh_no, lng_doh_no, blnEOF)
         pData(C_OWNER_ORG_ID) = GetParam(out_OWNER_ORG_ID, lng_OWNER_ORG_ID, blnEOF)
         pData(C_OWNER_ORG_CODE_SCODE) = GetParam(out_owner_org_code_scode, lng_owner_org_code_scode, blnEOF)
         pData(C_OWNER_ORG_NAME) = GetParam(out_OWNER_ORG_NAME, lng_OWNER_ORG_NAME, blnEOF)
         pData(C_IN_REPAIR_DATE) = GetParam(out_in_repair_date, lng_in_repair_date, blnEOF)
         pData(C_DOC_NO) = GetParam(out_DOC_NO, lng_DOC_NO, blnEOF)
         pData(C_ENGINE_NUM_OLD) = GetParam(out_engine_num_old, lng_engine_num_old, blnEOF)
         pData(C_ENGINE_NUM_NEW) = GetParam(out_engine_num_new, lng_engine_num_new, blnEOF)
         pData(C_PART_NAME) = GetParam(out_PART_NAME, lng_PART_NAME, blnEOF)
         pData(C_MAKE_NAME) = GetParam(out_MAKE_NAME, lng_MAKE_NAME, blnEOF)
         Call GetData(pData)
         Call PrintDetail(count)
      Next count
      
      Call PrintFooter
      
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

Private Sub PrintDetail(pValue As Long)
On Error GoTo ErrHandle

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sDetail As String
   sDetail = str(pValue) & "|" & mReport.DOH_NO & "|" & mReport.OWNER_ORG_CODE_SCODE & "|" & mReport.in_REPAIR_DATE
   sDetail = sDetail & "|" & mReport.DOC_NO & "|" & mReport.ENGINE_NUM_OLD & "|" & mReport.ENGINE_NUM_NEW & "|" & mReport.PART_NAME & "|" & mReport.MAKE_NAME
   
   
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************

   .FontBold = False
   .FontSize = 12
   .TableBorder = tbNone
   
   Call CheckNewPageOfReport(mVSP, mCol, CONST_FORMAT_TABLE_DETAIL, sDetail, mVSP.PageHeight - (mVSP.MarginBottom + 300))
   
   Call .AddTable(CONST_FORMAT_TABLE_DETAIL, "", sDetail, mCol, , , , , , True)
      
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
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Function GetData(pData() As String) As Boolean
On Error GoTo ErrHandle
   GetData = False
   
   mReport.DOC_NO = pData(C_DOC_NO)
   mReport.OWNER_ORG_ID = pData(C_OWNER_ORG_ID)
   mReport.OWNER_ORG_CODE_SCODE = Format_OrgAddress(pData(C_OWNER_ORG_CODE_SCODE), True)
   mReport.OWNER_ORG_NAME = pData(C_OWNER_ORG_NAME)
   mReport.in_REPAIR_DATE = UserDateToThai(pData(C_IN_REPAIR_DATE))
   If Len(pData(C_DOH_NO)) > 0 Then
      mReport.DOH_NO = Format_Machine(pData(C_DOH_NO))
   Else
      mReport.DOH_NO = ""
   End If
   mReport.ENGINE_NUM_OLD = pData(C_ENGINE_NUM_OLD)
   mReport.ENGINE_NUM_NEW = pData(C_ENGINE_NUM_NEW)
   mReport.PART_NAME = pData(C_PART_NAME)
   mReport.MAKE_NAME = pData(C_MAKE_NAME)
   GetData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRecord")
   err.Raise gErrhandler.LastErrNo, "GetRecord", gErrhandler.LastErrMsg
End Function

Private Sub ClearParam()
On Error GoTo ErrHandle
    Dim i As Integer
    For i = 1 To mParam.count
        mParam.Remove 1
    Next i
    Set mParam = Nothing
    Set mParam = New Collection
    
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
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

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

   With mVSP
   
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   
      .FontName = G_FONTNAMEBOTTOM
      .FontSize = G_FONTSIZEBOTTOM
      .FontBold = G_FONTBOLDBOTTOM
      
      yy = mVSP.currentY
      XX = mVSP.currentX
      .currentX = mVSP.MarginLeft
      .currentY = mVSP.PageHeight - (mVSP.MarginBottom + 300)
      .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      .TextAlign = taLeftMiddle
      .Text = "รหัสรายงาน : " & SCREEN_ID
      .TextAlign = taCenterMiddle
      .Text = "กรมทางหลวง"
      .TextAlign = taRightMiddle
      .Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
      .currentX = XX
      .currentY = yy
      
'*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
      
   End With
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintFooter")
   err.Raise gErrhandler.LastErrNo, "PrintFooter", gErrhandler.LastErrMsg
End Sub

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
   Call gErrhandler.LogError(MODULE_NAME, "SET_FORMATPAGE")
   err.Raise gErrhandler.LastErrNo, "SET_FORMATPAGE", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle

Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sCaption1 As String, sCaption2 As String
Dim LastY As Double


   sCaption1 = "ลำดับ|หมายเลข|ศูนย์เครื่องจักรกล|วันที่เข้าซ่อม|เลขที่ พ.6-01|หมายเลข|หมายเลข|ชื่อพัสดุ|ชื่อยี่ห้อพัสดุ" & VSP_NEW_LINE
   sCaption2 = "ที่|เครื่องจักรกล|ต้นสังกัด|||เครื่องยนต์เก่า|เครื่องยนต์ใหม่||" & VSP_NEW_LINE
   
   With mVSP
'*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
'***************************************************
   .TableBorder = tbColumns
   .FontBold = False
   .FontSize = 12
   
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'top
   LastY = .currentY
   
   Call .AddTable(CONST_FORMAT_TABLE, "", sCaption1, mCol, , , , , , True)
   Call .AddTable(CONST_FORMAT_TABLE, "", sCaption2, mCol, , , , , , True)
   
   .DrawLine mVSP.MarginLeft, LastY, mVSP.MarginLeft, mVSP.currentY 'left
   .DrawLine mVSP.PageWidth - mVSP.MarginRight, LastY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'right
   
   .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY 'bottom
   
   
'*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
'***************************************************
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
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
      sCaption1 = "ศูนย์เครื่องจักรกล|" & mParam("ORG_FULLCODE_FROM") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_FROM") & "  ถึง " & mParam("ORG_FULLCODE_TO") & space$(1) & ":" & space$(1) & mParam("ORG_NAME_TO") & VSP_NEW_LINE
   End If
   
Dim constTable As String
constTable = "<9|<91" & VSP_NEW_LINE
   
   Call .AddTable(constTable, "", sCaption1, mCol, , , , , , True)
   
   If mParam("EQ_TYPE_CODE_FROM") <> "" Then
      If mParam("EQ_TYPE_CODE_TO") <> "" Then
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักรกล : " & mParam("EQ_TYPE_CODE_FROM") & "  " & mParam("EQ_TYPE_NAME_FROM") & " ถึง " & mParam("EQ_TYPE_CODE_TO") & "  " & mParam("EQ_TYPE_NAME_TO"), mCol, , , , , , True)
      Else
         Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|รหัสประเภทเครื่องจักรกล : " & mParam("EQ_TYPE_CODE_FROM") & "  " & mParam("EQ_TYPE_NAME_FROM"), mCol, , , , , , True)
      End If
   End If
   
   If Len(mParam("DOH_NO")) > 0 Then
      Call mVSP.AddTable(CONST_FORMAT_CONDITION_REPORT, " ", PrintTextCondition(blPrintCondition) & "|หมายเลขเครื่องจักร " & mParam("DOH_NO") & "|" & VSP_NEW_LINE, mCol, , , , , , True)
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
