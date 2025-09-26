VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR124"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False


Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR124"
Private Const SCREEN_ID = "EMSR124"
Private Const TITLE_NAME = "สรุปผลการตรวจสอบรายงานคงคลังเครื่องจักร/ยานพาหนะ ประจำปี"
Private Const TITLE_NAME2 = "ประจำปีงบประมาณ"
Private Const C_ORIENTATION = orPortrait
Private Const C_HEAD_FILE_FORMAT As String = "<19|^70|>13;"
Private Const C_HEAD_FILE_FORMAT1 As String = "<75|>25;"
Private Const COLUMN_FORMAT  As String = "^7|^22|^7|^6|^6|^6|^6|^6|^6|^7;"
Private Const DETAIL_FORMAT  As String = "^7|<22|^7|^6|^6|^6|^6|^6|^6|^7;"
Private Const DETAIL_TOTAL  As String = "^7|>22|^7|^6|^6|^6|^6|^6|^6|^7;"


Private Const DETAIL2_FORMAT As String = "<51|<12|>8|>15|>15|>15|>15;"

Private Const CONST_COL_COUNT = 13
Private Const CONST_ORG_TASK = 0 '[n] ประเภทงานของหน่วยงาน
Private Const CONST_ORG_LEVEL = 1 '[n]   ระดับของหน่วยงาน
Private Const CONST_ORG_CODE = 2 '[n] รหัสหน่วยงาน
Private Const CONST_ORG_SUBCODE = 3 '[n] รหัสย่อยหน่วยงาน
Private Const CONST_ORG_NAME = 4 '[n] ชื่อประเภทเครื่องจักร
Private Const CONST_EQ_TOTAL = 5 '[n] จำนวนในรายงานคงคลัง
Private Const CONST_IND_COUNT_5 = 6 '[n] จำนวนของเครื่องจักรสภาพดัชนี 5
Private Const CONST_IND_COUNT_4 = 7 '[n] จำนวนของเครื่องจักรสภาพดัชนี 4
Private Const CONST_IND_COUNT_3 = 8 '[n] จำนวนของเครื่องจักรสภาพดัชนี 3
Private Const CONST_IND_COUNT_2 = 9 '[n] จำนวนของเครื่องจักรสภาพดัชนี 2
Private Const CONST_IND_COUNT_1 = 10 '[n] จำนวนของเครื่องจักรสภาพดัชนี 1
Private Const CONST_IND_COUNT_0 = 11 '[n] จำนวนของเครื่องจักรสภาพดัชนี 0
Private Const CONST_DISPOSAL_COUNT = 12 '[n] จำนวนของเครื่องจักรที่ควรจำหน่าย

Private Type EQ_TOTAL
   
    EQ_TOTAL As Long
    IND_COUNT_5 As Long
    IND_COUNT_4 As Long
    IND_COUNT_3 As Long
    IND_COUNT_2 As Long
    IND_COUNT_1 As Long
    IND_COUNT_0 As Long
    DISPOSAL_COUNT As Long
   
End Type


Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Dim Rowcount As Long
Dim pDataReturn() As String
Dim pData() As String
Dim flaglastrec As Boolean
Dim EQTotal(0 To 0) As EQ_TOTAL
Dim EQNetTotal(0 To 0) As EQ_TOTAL
Dim strCaption As String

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

Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(ErrCode As Long) As Boolean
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

Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   If Not Operate(ErrCode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

      If mVSP.SaveFile Then
        If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
      
      If flaglastrec = True Then mVSP.CancelPrintFile = False
      
      Call PrintFooter
      
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If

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
   Dim strDate As String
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
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
      
      strYear = mParam("BUDGET_YEAR")
      
      ' ======= Default Report Head  ================
      
      mOverlayY = .currentY
      
      .TableBorder = tbNone
       
      .FontName = G_FONTNAMETOP
      strDate = GetServerUserDate(True)
      
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", gCurrBudgetEquipDesc & "|" & TITLE_NAME & Space$(1) & strYear & "|" & ";", pCol, , , , , , True)
         Call .TableCell(14, tcFontSize, 1, 1, 1, 2)
         Call .TableCell(16, tcFontSize, 1, 2, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable
      
      strprint = "เงื่อนไข: ประเภทข้อมูล "
      
      If Trim$(mParam("OPTION_TYPE")) = "EQ_IND" Then
         strCaption = "สภาพดัชนี"
      Else '"EQ_STATUS"
         strCaption = "สถานะเครื่องจักร"
      End If
      
      strprint = strprint & strCaption
      
      'strprint = strprint & " ,ปีงบประมาณ" & Space$(1) & strYear
      
      If Trim$(mParam("ORG_CODE_FROM")) <> "" Then
         If Trim$(mParam("ORG_CODE_TO")) <> "" And Trim$(mParam("ORG_CODE_TO")) <> Trim$(mParam("ORG_CODE_FROM")) Then
            strprint = strprint & "ศูนย์เครื่องจักรกล" & Space$(1) & mParam("ORG_CODE_FROM") & " " & mParam("ORG_NAME_FROM")
            strprint = strprint & " ถึง" & Space$(1) & mParam("ORG_CODE_TO") & " " & mParam("ORG_NAME_TO")
         Else
            strprint = strprint & ", ศูนย์เครื่องจักรกล" & Space$(1) & mParam("ORG_CODE_FROM") & " " & mParam("ORG_NAME_FROM")
         End If
      End If
      
      .StartTable
         Call .AddTable_MAdj(C_HEAD_FILE_FORMAT1, "|" & "วันที่พิมพ์ : " & strDate & ";", pCol, "")
         Call .TableCell(14, tcFontSize, 1, 1)
         Call .TableCell(False, tcFontBold, 1, 2)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 2)
      .EndTable
      
      .FontSize = 14
      Call .AddTable_MAdj("<100|;", strprint & "|;", pCol, "")
      
      Call PrintHeader

      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If .CancelPrintFile Then .CancelPrintFile = False
         End If
      End If
      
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
Dim sTableHead1 As String, sTableHead2 As String

   If Not mblnPrintHeader Then Exit Sub
   
   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   
   
   
   sTableHead1 = "รหัส|ศูนย์เครื่องจักรกล|รายงาน  คงคลัง|||||||สมควร  จำน่าย;"
   If Trim$(mParam("OPTION_TYPE")) = "EQ_IND" Then
      sTableHead2 = "|||5|4|3|2|1|0|;"
   Else '"EQ_STATUS"
      sTableHead2 = "|||F|E|D|C|B|A|;"
   End If
   
   
   mVSP.StartTable
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead1, pCol(), , , , , False)
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead2, pCol(), , , , , False)
   Call mVSP.TableCell(2, tcRowSpan, 1, 1, 2, 3)
   Call mVSP.TableCell(2, tcRowSpan, 1, 10, 2, 10)
   Call mVSP.TableCell(6, tcColSpan, 1, 4, 1, 9)
   'Call mVSP.TableCell("สภาพดัชนี", tcText, 1, 4)
   Call mVSP.TableCell(strCaption, tcText, 1, 4)
   
   Call mVSP.TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 10)
   mVSP.EndTable
   
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetData(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim lngRowCount As Long, lngColCount As Long
Dim i As Long


   GetData = False

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   
   If Trim$(mParam("OPTION_TYPE")) = "EQ_IND" Then
      If Not SASDAddVar(gSaSc, pSASD, "DATA_GROUP", "1") Then GoTo BEFORE_EXIT
   Else '"EQ_STATUS"
      If Not SASDAddVar(gSaSc, pSASD, "DATA_GROUP", "2") Then GoTo BEFORE_EXIT
   End If
      
   If Trim$(mParam("ORG_CODE_FROM")) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", Trim$(Replace(mParam("ORG_CODE_FROM"), "-", ""))) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", Trim$(Replace(mParam("ORG_CODE_FROM"), "-", ""))) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(mParam("ORG_CODE_TO")) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Trim$(Replace(mParam("ORG_CODE_TO"), "-", ""))) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Trim$(Replace(mParam("ORG_CODE_TO"), "-", ""))) Then GoTo BEFORE_EXIT
   End If
   
   
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_RepEMSR124", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSaSc, rcode, ErrCode) Then
      If ErrCode <> RET_DATA_NOT_FOUND Then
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
   Rowcount = val(sData)
   mArray.Clear
   mArray.init (CONST_COL_COUNT)
      For i = 0 To Rowcount - 1
         
         Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
         pData(CONST_ORG_TASK) = pDataReturn(0) '[n] ประเภทงานของหน่วยงาน
         pData(CONST_ORG_LEVEL) = pDataReturn(1) '[n]   ระดับของหน่วยงาน
         pData(CONST_ORG_CODE) = pDataReturn(2) '[n] รหัสหน่วยงาน
         pData(CONST_ORG_SUBCODE) = pDataReturn(3) '[n] รหัสย่อยหน่วยงาน
         pData(CONST_ORG_NAME) = pDataReturn(4) '[n] ชื่อประเภทเครื่องจักร
         pData(CONST_EQ_TOTAL) = pDataReturn(5) '[n] จำนวนในรายงานคงคลัง
         pData(CONST_IND_COUNT_5) = pDataReturn(6) '[n] จำนวนของเครื่องจักรสภาพดัชนี 5
         pData(CONST_IND_COUNT_4) = pDataReturn(7) '[n] จำนวนของเครื่องจักรสภาพดัชนี 4
         pData(CONST_IND_COUNT_3) = pDataReturn(8) '[n] จำนวนของเครื่องจักรสภาพดัชนี 3
         pData(CONST_IND_COUNT_2) = pDataReturn(9) '[n] จำนวนของเครื่องจักรสภาพดัชนี 2
         pData(CONST_IND_COUNT_1) = pDataReturn(10) '[n] จำนวนของเครื่องจักรสภาพดัชนี 1
         pData(CONST_IND_COUNT_0) = pDataReturn(11) '[n] จำนวนของเครื่องจักรสภาพดัชนี 0
         pData(CONST_DISPOSAL_COUNT) = pDataReturn(12) '[n] จำนวนของเครื่องจักรที่ควรจำหน่าย
         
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


Private Function Operate(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long
Dim pData() As String
Dim iRow As Long
      Operate = False
      
      If Not GetData(ErrCode) Then Exit Function
      
      
      With mVSP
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
      ReDim pData(0 To CONST_COL_COUNT - 1) As String
      iRow = 1
      For i = 1 To mArray.ItemCount
      
         If i <> 1 Then
            If Trim$(mArray.data(i, CONST_ORG_TASK)) <> Trim$(mArray.data(i - 1, CONST_ORG_TASK)) Then
                   Call PrintTotal
            Else
                If Trim$(mArray.data(i - 1, CONST_ORG_LEVEL)) = Trim$(gOrgLevel.Region) Then
                   If Trim$(mArray.data(i, CONST_ORG_LEVEL)) <> Trim$(gOrgLevel.Province) Then
                     Call PrintTotal
                   End If
                Else
                   If Trim$(mArray.data(i, CONST_ORG_LEVEL)) = Trim$(gOrgLevel.Region) Then
                      Call PrintTotal
                   End If
                End If
            End If
         End If
      
         pData(CONST_ORG_TASK) = mArray.data(i, CONST_ORG_TASK)
         pData(CONST_ORG_LEVEL) = mArray.data(i, CONST_ORG_LEVEL)
         pData(CONST_ORG_CODE) = mArray.data(i, CONST_ORG_CODE)
         pData(CONST_ORG_SUBCODE) = mArray.data(i, CONST_ORG_SUBCODE)
         pData(CONST_ORG_NAME) = mArray.data(i, CONST_ORG_NAME)
         pData(CONST_EQ_TOTAL) = IIf(val(mArray.data(i, CONST_EQ_TOTAL)) = 0, "-", Format_Number(mArray.data(i, CONST_EQ_TOTAL), 0, True))
         pData(CONST_IND_COUNT_5) = IIf(val(mArray.data(i, CONST_IND_COUNT_5)) = 0, "-", Format_Number(mArray.data(i, CONST_IND_COUNT_5), 0, True))
         pData(CONST_IND_COUNT_4) = IIf(val(mArray.data(i, CONST_IND_COUNT_4)) = 0, "-", Format_Number(mArray.data(i, CONST_IND_COUNT_4), 0, True))
         pData(CONST_IND_COUNT_3) = IIf(val(mArray.data(i, CONST_IND_COUNT_3)) = 0, "-", Format_Number(mArray.data(i, CONST_IND_COUNT_3), 0, True))
         pData(CONST_IND_COUNT_2) = IIf(val(mArray.data(i, CONST_IND_COUNT_2)) = 0, "-", Format_Number(mArray.data(i, CONST_IND_COUNT_2), 0, True))
         pData(CONST_IND_COUNT_1) = IIf(val(mArray.data(i, CONST_IND_COUNT_1)) = 0, "-", Format_Number(mArray.data(i, CONST_IND_COUNT_1), 0, True))
         pData(CONST_IND_COUNT_0) = IIf(val(mArray.data(i, CONST_IND_COUNT_0)) = 0, "-", Format_Number(mArray.data(i, CONST_IND_COUNT_0), 0, True))
         pData(CONST_DISPOSAL_COUNT) = IIf(val(mArray.data(i, CONST_DISPOSAL_COUNT)) = 0, "-", Format_Number(mArray.data(i, CONST_DISPOSAL_COUNT), 0, True))
         
         
         strprint = pData(CONST_ORG_CODE) & "-" & pData(CONST_ORG_SUBCODE) & "|" & _
                     pData(CONST_ORG_NAME) & "|" & _
                     pData(CONST_EQ_TOTAL) & "|" & _
                     pData(CONST_IND_COUNT_5) & "|" & _
                     pData(CONST_IND_COUNT_4) & "|" & _
                     pData(CONST_IND_COUNT_3) & "|" & _
                     pData(CONST_IND_COUNT_2) & "|" & _
                     pData(CONST_IND_COUNT_1) & "|" & _
                     pData(CONST_IND_COUNT_0) & "|" & _
                     pData(CONST_DISPOSAL_COUNT) & ";"
         Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
         Call AddTotal(i)
         iRow = iRow + 1
         
      Next i
      
      Call PrintTotal
      Call PrintNetTotal
      flaglastrec = True
      .TableBorder = tbNone
      .EndDoc
   
   End With

   Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)

      Operate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintTotal()
On Error GoTo ErrHandle
Dim strprint As String
Dim pCol() As Long
Dim pData() As String
ReDim pData(0 To CONST_COL_COUNT - 1) As String

pData(CONST_EQ_TOTAL) = IIf(val(CStr(EQTotal(0).EQ_TOTAL)) = 0, "-", Format_Number(CStr(EQTotal(0).EQ_TOTAL), 0, True))
pData(CONST_IND_COUNT_5) = IIf(val(CStr(EQTotal(0).IND_COUNT_5)) = 0, "-", Format_Number(CStr(EQTotal(0).IND_COUNT_5), 0, True))
pData(CONST_IND_COUNT_4) = IIf(val(CStr(EQTotal(0).IND_COUNT_4)) = 0, "-", Format_Number(CStr(EQTotal(0).IND_COUNT_4), 0, True))
pData(CONST_IND_COUNT_3) = IIf(val(CStr(EQTotal(0).IND_COUNT_3)) = 0, "-", Format_Number(CStr(EQTotal(0).IND_COUNT_3), 0, True))
pData(CONST_IND_COUNT_2) = IIf(val(CStr(EQTotal(0).IND_COUNT_2)) = 0, "-", Format_Number(CStr(EQTotal(0).IND_COUNT_2), 0, True))
pData(CONST_IND_COUNT_1) = IIf(val(CStr(EQTotal(0).IND_COUNT_1)) = 0, "-", Format_Number(CStr(EQTotal(0).IND_COUNT_1), 0, True))
pData(CONST_IND_COUNT_0) = IIf(val(CStr(EQTotal(0).IND_COUNT_0)) = 0, "-", Format_Number(CStr(EQTotal(0).IND_COUNT_0), 0, True))
pData(CONST_DISPOSAL_COUNT) = IIf(val(CStr(EQTotal(0).DISPOSAL_COUNT)) = 0, "-", Format_Number(CStr(EQTotal(0).DISPOSAL_COUNT), 0, True))

   strprint = "|" & _
               "รวม" & "|" & _
               pData(CONST_EQ_TOTAL) & "|" & _
               pData(CONST_IND_COUNT_5) & "|" & _
               pData(CONST_IND_COUNT_4) & "|" & _
               pData(CONST_IND_COUNT_3) & "|" & _
               pData(CONST_IND_COUNT_2) & "|" & _
               pData(CONST_IND_COUNT_1) & "|" & _
               pData(CONST_IND_COUNT_0) & "|" & _
               pData(CONST_DISPOSAL_COUNT) & ";"
   mVSP.FontBold = True
   Call mVSP.AddTable(DETAIL_TOTAL, "", strprint, pCol(), , , , , , True)
   mVSP.FontBold = False
   EQTotal(0).EQ_TOTAL = 0
   EQTotal(0).IND_COUNT_5 = 0
   EQTotal(0).IND_COUNT_4 = 0
   EQTotal(0).IND_COUNT_3 = 0
   EQTotal(0).IND_COUNT_2 = 0
   EQTotal(0).IND_COUNT_1 = 0
   EQTotal(0).IND_COUNT_0 = 0
   EQTotal(0).DISPOSAL_COUNT = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub

Private Sub PrintNetTotal()
On Error GoTo ErrHandle
Dim strprint As String
Dim pCol() As Long
Dim pData() As String
ReDim pData(0 To CONST_COL_COUNT - 1) As String

pData(CONST_EQ_TOTAL) = IIf(val(CStr(EQNetTotal(0).EQ_TOTAL)) = 0, "-", Format_Number(CStr(EQNetTotal(0).EQ_TOTAL), 0, True))
pData(CONST_IND_COUNT_5) = IIf(val(CStr(EQNetTotal(0).IND_COUNT_5)) = 0, "-", Format_Number(CStr(EQNetTotal(0).IND_COUNT_5), 0, True))
pData(CONST_IND_COUNT_4) = IIf(val(CStr(EQNetTotal(0).IND_COUNT_4)) = 0, "-", Format_Number(CStr(EQNetTotal(0).IND_COUNT_4), 0, True))
pData(CONST_IND_COUNT_3) = IIf(val(CStr(EQNetTotal(0).IND_COUNT_3)) = 0, "-", Format_Number(CStr(EQNetTotal(0).IND_COUNT_3), 0, True))
pData(CONST_IND_COUNT_2) = IIf(val(CStr(EQNetTotal(0).IND_COUNT_2)) = 0, "-", Format_Number(CStr(EQNetTotal(0).IND_COUNT_2), 0, True))
pData(CONST_IND_COUNT_1) = IIf(val(CStr(EQNetTotal(0).IND_COUNT_1)) = 0, "-", Format_Number(CStr(EQNetTotal(0).IND_COUNT_1), 0, True))
pData(CONST_IND_COUNT_0) = IIf(val(CStr(EQNetTotal(0).IND_COUNT_0)) = 0, "-", Format_Number(CStr(EQNetTotal(0).IND_COUNT_0), 0, True))
pData(CONST_DISPOSAL_COUNT) = IIf(val(CStr(EQNetTotal(0).DISPOSAL_COUNT)) = 0, "-", Format_Number(CStr(EQNetTotal(0).DISPOSAL_COUNT), 0, True))

   strprint = "|" & _
               "รวมทั้งสิน" & "|" & _
               pData(CONST_EQ_TOTAL) & "|" & _
               pData(CONST_IND_COUNT_5) & "|" & _
               pData(CONST_IND_COUNT_4) & "|" & _
               pData(CONST_IND_COUNT_3) & "|" & _
               pData(CONST_IND_COUNT_2) & "|" & _
               pData(CONST_IND_COUNT_1) & "|" & _
               pData(CONST_IND_COUNT_0) & "|" & _
               pData(CONST_DISPOSAL_COUNT) & ";"
   mVSP.FontBold = True
   Call mVSP.AddTable(DETAIL_TOTAL, "", strprint, pCol(), , , , , , True)
   mVSP.FontBold = False
   EQNetTotal(0).EQ_TOTAL = 0
   EQNetTotal(0).IND_COUNT_5 = 0
   EQNetTotal(0).IND_COUNT_4 = 0
   EQNetTotal(0).IND_COUNT_3 = 0
   EQNetTotal(0).IND_COUNT_2 = 0
   EQNetTotal(0).IND_COUNT_1 = 0
   EQNetTotal(0).IND_COUNT_0 = 0
   EQNetTotal(0).DISPOSAL_COUNT = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintNetTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintNetTotal", gErrhandler.LastErrMsg
End Sub

Private Sub AddTotal(ByVal Index As Long)
On Error GoTo ErrHandle

   EQTotal(0).EQ_TOTAL = EQTotal(0).EQ_TOTAL + val(mArray.data(Index, CONST_EQ_TOTAL))
   EQTotal(0).IND_COUNT_5 = EQTotal(0).IND_COUNT_5 + val(mArray.data(Index, CONST_IND_COUNT_5))
   EQTotal(0).IND_COUNT_4 = EQTotal(0).IND_COUNT_4 + val(mArray.data(Index, CONST_IND_COUNT_4))
   EQTotal(0).IND_COUNT_3 = EQTotal(0).IND_COUNT_3 + val(mArray.data(Index, CONST_IND_COUNT_3))
   EQTotal(0).IND_COUNT_2 = EQTotal(0).IND_COUNT_2 + val(mArray.data(Index, CONST_IND_COUNT_2))
   EQTotal(0).IND_COUNT_1 = EQTotal(0).IND_COUNT_1 + val(mArray.data(Index, CONST_IND_COUNT_1))
   EQTotal(0).IND_COUNT_0 = EQTotal(0).IND_COUNT_0 + val(mArray.data(Index, CONST_IND_COUNT_0))
   EQTotal(0).DISPOSAL_COUNT = EQTotal(0).DISPOSAL_COUNT + val(mArray.data(Index, CONST_DISPOSAL_COUNT))
   
   EQNetTotal(0).EQ_TOTAL = EQNetTotal(0).EQ_TOTAL + val(mArray.data(Index, CONST_EQ_TOTAL))
   EQNetTotal(0).IND_COUNT_5 = EQNetTotal(0).IND_COUNT_5 + val(mArray.data(Index, CONST_IND_COUNT_5))
   EQNetTotal(0).IND_COUNT_4 = EQNetTotal(0).IND_COUNT_4 + val(mArray.data(Index, CONST_IND_COUNT_4))
   EQNetTotal(0).IND_COUNT_3 = EQNetTotal(0).IND_COUNT_3 + val(mArray.data(Index, CONST_IND_COUNT_3))
   EQNetTotal(0).IND_COUNT_2 = EQNetTotal(0).IND_COUNT_2 + val(mArray.data(Index, CONST_IND_COUNT_2))
   EQNetTotal(0).IND_COUNT_1 = EQNetTotal(0).IND_COUNT_1 + val(mArray.data(Index, CONST_IND_COUNT_1))
   EQNetTotal(0).IND_COUNT_0 = EQNetTotal(0).IND_COUNT_0 + val(mArray.data(Index, CONST_IND_COUNT_0))
   EQNetTotal(0).DISPOSAL_COUNT = EQNetTotal(0).DISPOSAL_COUNT + val(mArray.data(Index, CONST_DISPOSAL_COUNT))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddTotal")
   Err.Raise gErrhandler.LastErrNo, "AddTotal", gErrhandler.LastErrMsg
End Sub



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




