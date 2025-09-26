VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR126"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptEMSR126"
Private Const SCREEN_ID = "EMSR126"
Private Const TITLE_NAME = "สรุปผลรายงานคงคลังเครื่องจักร/ยานพาหนะ ประจำปี"
Private Const TITLE_NAME2 = "ประจำปีงบประมาณ"
Private Const C_ORIENTATION = orPortrait

Private Const NEW_LINE As String = ";" 'VSP NEW LINE SYMBOL

Private Const C_HEAD_FILE_FORMAT As String = "<25|^60|>15" & NEW_LINE

Private Const COLUMN_FORMAT_EQ_TYPE  As String = "^7|^15|^10|^25|^15" & NEW_LINE
Private Const DETAIL_FORMAT_EQ_TYPE  As String = "^7|^15|^10|<25|<15" & NEW_LINE
Private Const COLUMN_FORMAT_ORG_CODE  As String = "^7|^10|^25|^15|^15" & NEW_LINE
Private Const DETAIL_FORMAT_ORG_CODE  As String = "^7|^10|<25|^15|<15" & NEW_LINE

Private Const CONST_COL_COUNT = 7
Private Const CONST_NO = 0
Private Const CONST_EQ_IND_ID = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_ORG_CODE = 3
Private Const CONST_ORG_SUBCODE = 4
Private Const CONST_ORG_NAME = 5
Private Const CONST_REMARK = 6

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1

Private mArray As CgrdArray
Private mExcel As Object

Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private mExportCol As String
Private mExportData As String

Private RowCount As Long
Private pDataReturn() As String
Private pData() As String
Private flaglastrec As Boolean
Private RowIndex As Long

Private mOverlayY As Double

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
   Set mArray = Nothing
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

Private Function clsReport_ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(Errcode As Long) As Boolean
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

Private Function clsReport_Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   If Not Operate(Errcode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   mVSP.CancelPrintFile = mVSP.SaveFile And Not flaglastrec
       
   Call PrintFooterGlobal(mVSP, SCREEN_ID)
      
   mVSP.CancelPrintFile = False

BEFORE_EXIT:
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
   Dim strYear As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String, strCaption As String
   Dim pCol() As Long
   
   Dim strprint As String
   Dim strFormat As String
   Dim strorg_code As String
   Dim strorg_desc As String
   Dim strEq_ind_id As String
   
   With mVSP
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
      
      strYear = mParam("BUDGET_YEAR")
      
      ' ======= Default Report Head  ================
      mOverlayY = .currentY
      
      .TableBorder = tbNone
       
      .FontName = G_FONTNAMETOP
      strDate = GetServerUserDate(True)
      
      strprint = gCurrBudgetEquipDesc & "|" & TITLE_NAME & Space$(3) & strYear & "|" & NEW_LINE
      
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", strprint, pCol, , , , , , True)
         Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 1, 1, 2)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2)
      .EndTable
      
      If Trim$(mParam("OPTION_TYPE")) = "EQ_IND" Then
         strCaption = "สภาพดัชนี"
      Else '"EQ_STATUS"
         strCaption = "สถานะเครื่องจักร"
      End If
      
      strprint = "เงื่อนไข: "
      
      If Trim$(mParam("EQ_IND_ID_FROM")) <> "" Then
         If Trim$(mParam("EQ_IND_ID_TO")) <> "" And mParam("EQ_IND_ID_FROM") <> mParam("EQ_IND_ID_TO") Then
            strprint = strprint & strCaption & Space$(1) & mParam("EQ_IND_ID_FROM")
            strprint = strprint & " ถึง" & Space$(1) & mParam("EQ_IND_ID_TO") & ", "
         Else
            strprint = strprint & strCaption & Space$(1) & mParam("EQ_IND_ID_FROM") & ", "
         End If
      End If
      
      If Trim$(mParam("EQ_TYPE_CODE_FROM")) <> "" Then
         If Trim$(mParam("EQ_TYPE_CODE_TO")) <> "" And Trim$(mParam("EQ_TYPE_CODE_FROM")) <> Trim$(mParam("EQ_TYPE_CODE_TO")) Then
            strprint = strprint & "กลุ่มเครื่องจักร" & Space$(1) & mParam("EQ_TYPE_CODE_FROM")
            strprint = strprint & " ถึง" & Space$(1) & mParam("EQ_TYPE_CODE_TO") & ", "
         Else
            strprint = strprint & "กลุ่มเครื่องจักร" & Space$(1) & mParam("EQ_TYPE_CODE_FROM") & ", "
         End If
      End If
      
      If Trim$(mParam("ORG_CODE_FROM")) <> "" Then
         If Trim$(mParam("ORG_CODE_TO")) <> "" And Trim$(mParam("ORG_CODE_TO")) <> Trim$(mParam("ORG_CODE_FROM")) Then
            strprint = strprint & "ศูนย์เครื่องจักรกล" & Space$(1) & mParam("ORG_CODE_FROM") & " " & mParam("ORG_NAME_FROM")
            strprint = strprint & " ถึง" & Space$(1) & mParam("ORG_CODE_TO") & " " & mParam("ORG_NAME_TO") & ", "
         Else
            strprint = strprint & "ศูนย์เครื่องจักรกล" & Space$(1) & mParam("ORG_CODE_FROM") & " " & mParam("ORG_NAME_FROM") & ", "
         End If
      End If
      
      If Trim$(mParam("TYPE_ORDER_BY")) = "EQ_TYPE" Then ' EQ_TYPE
         strprint = strprint & "เรียงตามหมายเลขเครื่องจักร"
      Else ' ORG_CODE
         strprint = strprint & "เรียงตามศูนย์เครื่องจักรกล"
      End If

      .StartTable
         Call .AddTable("<70|>30" & NEW_LINE, "", "|" & "วันที่พิมพ์ : " & strDate & NEW_LINE, pCol, , , , , False, True)
         Call .TableCell(14, tcFontSize, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 1)
      .EndTable
      
      .FontSize = 14
      Call .AddTable_MAdj("<100|" & NEW_LINE, strprint & "|" & NEW_LINE, pCol, "0.96")
      
      strFormat = "<90|<10" & NEW_LINE
      .FontSize = 14
      
      If mArray.ItemCount > 0 Then
         strprint = mArray.data(RowIndex, CONST_EQ_IND_ID)
      Else
         strprint = ""
      End If
      
      mExportCol = strCaption & "|"
      mExportData = strprint & "|"
      
      .ForceExportData = False
      
      Call .AddTable(strFormat, "", strCaption & " : " & strprint & "|" & NEW_LINE, pCol, , , , , False)
      
      .ForceExportData = True
      
      Call PrintHeader

      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
      .CancelPrintFile = False
      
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
   
   With mVSP
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      tbdTemp = mVSP.TableBorder
      .TableBorder = tbAll
      
      Call .AddExportCol(mExportCol)
      
      If Trim$(mParam("TYPE_ORDER_BY")) = "EQ_TYPE" Then ' EQ_TYPE
         sTableHead = "ลำดับที่|หมายเลขเครื่องจักร|ศูนย์เครื่องจักรกล|ชื่อศูนย์เครื่องจักรกล|หมายเหตุ" & NEW_LINE
         Call .AddTable(COLUMN_FORMAT_EQ_TYPE, "", sTableHead, pCol(), , , , , False)
         
      Else ' ORG_CODE
         sTableHead = "ลำดับที่|ศูนย์เครื่องจักรกล|ชื่อศูนย์เครื่องจักรกล|หมายเลขเครื่องจักร|หมายเหตุ" & NEW_LINE
         Call .AddTable(COLUMN_FORMAT_ORG_CODE, "", sTableHead, pCol(), , , , , False)
      End If
      
      .TableBorder = tbNone
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetData(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim lngRowCount As Long, lngColCount As Long
Dim i As Long


   GetData = False

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Trim$(mParam("TYPE_ORDER_BY")) = "EQ_TYPE" Then ' EQ_TYPE
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   Else  'ORG_CODE
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(mParam("OPTION_TYPE")) = "EQ_IND" Then
      If Not SASDAddVar(gSaSc, pSASD, "DATA_GROUP", "1") Then GoTo BEFORE_EXIT
   Else '"EQ_STATUS"
      If Not SASDAddVar(gSaSc, pSASD, "DATA_GROUP", "2") Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   
   If Trim$(mParam("EQ_IND_ID_FROM")) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_IND_ID_FROM", mParam("EQ_IND_ID_FROM")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "EQ_IND_ID_FROM", mParam("EQ_IND_ID_FROM")) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(mParam("EQ_IND_ID_TO")) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_IND_ID_TO", mParam("EQ_IND_ID_TO")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "EQ_IND_ID_TO", mParam("EQ_IND_ID_TO")) Then GoTo BEFORE_EXIT
   End If
  
   
   If mParam("EQ_TYPE_CODE_FROM") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", mParam("EQ_TYPE_CODE_FROM")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", mParam("EQ_TYPE_CODE_FROM")) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("EQ_TYPE_CODE_TO") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", mParam("EQ_TYPE_CODE_TO")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", mParam("EQ_TYPE_CODE_TO")) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("ORG_CODE_FROM") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", Replace(mParam("ORG_CODE_FROM"), "-", "")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", Replace(mParam("ORG_CODE_FROM"), "-", "")) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("ORG_CODE_TO") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Replace(mParam("ORG_CODE_TO"), "-", "")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Replace(mParam("ORG_CODE_TO"), "-", "")) Then GoTo BEFORE_EXIT
   End If
   
   
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_RepEMSR126", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSaSc, rcode, Errcode) Then
      If Errcode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   lngRowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   lngColCount = val(SASDGetValue(gSaSc, rcode, COL_COUNT))
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   
   sData = gSaSc.SASDGetValue(rcode, row_count)
   RowCount = val(sData)
   mArray.Clear
   mArray.init (CONST_COL_COUNT)
   RowIndex = 1
      For i = 0 To RowCount - 1
         
         Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
         pData(CONST_EQ_IND_ID) = pDataReturn(0)
         pData(CONST_DOH_NO) = Format_Machine(pDataReturn(1))
         pData(CONST_ORG_CODE) = pDataReturn(2)
         pData(CONST_ORG_SUBCODE) = pDataReturn(3)
         pData(CONST_ORG_NAME) = pDataReturn(4)
         pData(CONST_REMARK) = pDataReturn(5)
         mArray.Add pData()

      Next i
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Private Function Operate(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long
Dim iRow As Long
Dim blnPrintOrg As Boolean
Dim sOrgCode As String
Dim sOrgName As String
      Operate = False
      
      If Not GetData(Errcode) Then Exit Function
      
      
      With mVSP
      
      .newlineSymbol = NEW_LINE
      .TableSep = "|" & NEW_LINE
      
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      flaglastrec = False
      .StartDoc
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      iRow = 1
      blnPrintOrg = True
      For i = 1 To mArray.ItemCount
         If i <> 1 Then
            If Trim$(mArray.data(i, CONST_EQ_IND_ID)) <> Trim$(mArray.data(i - 1, CONST_EQ_IND_ID)) Then
               RowIndex = i
               iRow = 1
               blnPrintOrg = True
               mVSP.NewPage
            Else
              blnPrintOrg = False
            End If
         End If
         
         If Trim$(mParam("TYPE_ORDER_BY")) = "EQ_TYPE" Then ' EQ_TYPE
               strprint = iRow & "|" & _
                           mArray(i, CONST_DOH_NO) & "|" & _
                           mArray(i, CONST_ORG_CODE) & "-" & mArray(i, CONST_ORG_SUBCODE) & "|" & _
                           mArray(i, CONST_ORG_NAME) & "|" & _
                           mArray(i, CONST_REMARK) & NEW_LINE
               Call .AddExportCol(mExportData)
               Call .AddTable(DETAIL_FORMAT_EQ_TYPE, "", strprint, pCol(), , , , , , True)
            
         Else ' ORG_CODE
             If Not blnPrintOrg Then
                  If i <> 1 Then
                    If val(mArray.data(i, CONST_ORG_CODE) & mArray.data(i, CONST_ORG_SUBCODE)) <> _
                       val(mArray.data(i - 1, CONST_ORG_CODE) & mArray.data(i, CONST_ORG_SUBCODE)) Then
                       
                        sOrgCode = mArray(i, CONST_ORG_CODE) & "-" & mArray(i, CONST_ORG_SUBCODE)
                        sOrgName = mArray(i, CONST_ORG_NAME)
                       
                    Else
                        sOrgCode = ""
                        sOrgName = ""
                    End If
                  End If
              Else
                  sOrgCode = mArray(i, CONST_ORG_CODE) & "-" & mArray(i, CONST_ORG_SUBCODE)
                  sOrgName = mArray(i, CONST_ORG_NAME)
              End If
               
                    strprint = iRow & "|" & _
                                sOrgCode & "|" & _
                                sOrgName & "|" & _
                                mArray(i, CONST_DOH_NO) & "|" & _
                                mArray(i, CONST_REMARK) & NEW_LINE
               
               Call .AddExportCol(mExportData)
               Call .AddTable(DETAIL_FORMAT_ORG_CODE, "", strprint, pCol(), , , , , , True)
         End If
         iRow = iRow + 1
         
      Next i
      
      
      flaglastrec = True
      .TableBorder = tbNone
      .EndDoc
   
   End With

   Call PrintOverlayPageNo(mVSP, , mOverlayY)

   Operate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function


Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String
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
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.currentX = XX
   mVSP.currentY = yy
   mVSP.FontSize = strfontsize
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub




