VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR123"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR123"
Private Const SCREEN_ID = "EMSR123"
Private Const TITLE_NAME = "สรุปผลการตรวจสอบรายงานคงคลังเครื่องจักร/ยานพาหนะ แยกตามประเภทเครื่องจักร ประจำปี "
Private Const TITLE_NAME2 = "เงื่อนไข : ปีงบประมาณ "
Private Const C_ORIENTATION = orLandscape


Private Const C_HEAD_FILE_FORMAT As String = "<15|^70|>15;"
Private Const C_HEAD_FILE_FORMAT2 As String = "<100;"
Private Const C_HEAD_FILE_FORMAT3 As String = "<30|^40|>30;"
Private Const COLUMN_FORMAT  As String = "^!20|^!4|^!6|^!60|^!10;"
Private Const COLUMN_FORMAT2  As String = "^!20|^!4|^!6|^!5|^!5|^!5|^!5|^!5|^!5|^!5|^!5|^!5|^!5|^!5|^!5|^!10;"
Private Const DETAIL_FORMAT  As String = "<20|^4|>6|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5|<10;"
Private Const SUMTOTAL_FORMAT As String = ">20|^4|>6|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5|>5|<10;"
Private Const DETAIL_BOTTOM_FORMAT As String = "<20|<22|22|36;"
Private Const DETAIL_BOTTOM_FORMAT2 As String = "<20|<30|30|20;"


Private Const CONST_COL_COUNT = 16
Private Const CONST_EQ_TYPE_CODE = 0
Private Const CONST_EQ_TYPE_NAME = 1
Private Const CONST_REMARK = 2
Private Const CONST_EQ_TOTAL = 3
Private Const CONST_IND_COUNT_5 = 4
Private Const CONST_IND_COUNT_4 = 5
Private Const CONST_IND_COUNT_3 = 6
Private Const CONST_IND_COUNT_2 = 7
Private Const CONST_IND_COUNT_1 = 8
Private Const CONST_IND_COUNT_0 = 9
Private Const CONST_PERCENT_5 = 10
Private Const CONST_PERCENT_4 = 11
Private Const CONST_PERCENT_3 = 12
Private Const CONST_PERCENT_2 = 13
Private Const CONST_PERCENT_1 = 14
Private Const CONST_PERCENT_0 = 15


Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mSumTotal() As Double
Private OldDoh_no As String
Private mYear As String
Private yy As Long
Dim Row_id As Long
Dim FlagLastrow As Boolean
Dim mStartYHeader As Double
Dim mLastYofPage As Double
Dim flaglastrec As Boolean

Private lEQ As Long
Private lIND_COUNT_5 As Long
Private lIND_COUNT_4 As Long
Private lIND_COUNT_3 As Long
Private lIND_COUNT_2 As Long
Private lIND_COUNT_1 As Long
Private lIND_COUNT_0 As Long
Private dPERCENT_5 As Double
Private dPERCENT_4 As Double
Private dPERCENT_3 As Double
Private dPERCENT_2 As Double
Private dPERCENT_1 As Double
Private dPERCENT_0 As Double
Private lTOTAL_EQ As Long
Private lTOTAL_IND_COUNT_5 As Long
Private lTOTAL_IND_COUNT_4 As Long
Private lTOTAL_IND_COUNT_3 As Long
Private lTOTAL_IND_COUNT_2 As Long
Private lTOTAL_IND_COUNT_1 As Long
Private lTOTAL_IND_COUNT_0 As Long
Private dTOTAL_PERCENT_5 As Double
Private dTOTAL_PERCENT_4 As Double
Private dTOTAL_PERCENT_3 As Double
Private dTOTAL_PERCENT_2 As Double
Private dTOTAL_PERCENT_1 As Double
Private dTOTAL_PERCENT_0 As Double

Private mOverlayY As Double


Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    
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
   
   If Not Operate(True, Errcode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
      Previews = True
   
   
BEFORE_EXIT:
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(False, Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function






Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   Dim tblBorder As TableBorderSettings
   tblBorder = mVSP.TableBorder
   
   If mVSP.SaveFile Then
        If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
      
      
      If flaglastrec = True Then mVSP.CancelPrintFile = False
      
      Call PrintDetailButtom
      Call PrintFooter
      
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
'   If mLastYofPage <> 0 Then
'      Call mVSP.DrawLine(mVSP.MarginLeft, mStartYHeader, mVSP.MarginLeft, mLastYofPage)
'   End If
   
   
   mVSP.TableBorder = tblBorder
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
   Dim strtype As String
   Dim strprint As String
   Dim strDate As String
   Dim pCol() As Long
   
   With mVSP
      
      'TextAlign = mVSP.TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
      
      ' ======= Default Report Head  ================
      
      mOverlayY = .currentY
      
      .TableBorder = tbNone
      .FontName = G_FONTNAMETOP
           
      strprint = gCurrBudgetEquipDesc & "|" & TITLE_NAME & mYear & "|" & ";"
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", strprint, pCol(), , , , , , True)
         Call .TableCell(16, tcFontSize, 1, 1, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
            
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT3, "", "||" & GetReportDateTime & ";", pCol(), , , , , , True)
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
            
            
   
      strprint = "เงื่อนไข : ประเภทข้อมูล "
      
      If Trim$(mParam("OPTION_TYPE")) = "EQ_IND" Then
        strprint = strprint & "ดัชนีสภาพ"
      Else '"EQ_STATUS"
        strprint = strprint & "สถานะเครื่องจักร"
      End If
   
      'strprint = strprint & " ,ปีงบประมาณ " & mYear
      
      If Trim$(mParam("EQ_TYPE_CODE_FROM")) <> "" Then
         strprint = strprint & " ,กลุ่มเครื่องจักร " & mParam("EQ_TYPE_CODE_FROM")
         
         If mParam("EQ_TYPE_CODE_FROM") <> mParam("EQ_TYPE_CODE_TO") Then
            strprint = strprint & " ถึง " & mParam("EQ_TYPE_CODE_TO")
         End If
      End If
      If Trim$(mParam("ORG_ID")) <> "" Then
         strprint = strprint & " ,ศูนย์เครื่องจักรกล " & mParam("ORG_CODE") & " " & mParam("ORG_NAME") & "|" & ";"
      End If
      
      strprint = strprint & "|" & ";"
            
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT2, "", strprint, pCol(), , , , , False, True)
'         Call .TableCell(16, tcFontSize, 1, 2)
'         Call .TableCell(True, tcFontBold, 1, 2)
'         Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
      Call PrintHeader
      
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If .CancelPrintFile Then .CancelPrintFile = False
         End If
      End If
      
      .TableBorder = tblBorder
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
   mVSP.FontSize = 12
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   
   mVSP.TableBorder = tbTop
   mStartYHeader = mVSP.currentY
   
   
   
   If Trim$(mParam("OPTION_TYPE")) = "EQ_IND" Then
      sTableHead = "ประเภทเครื่องจักร|รหัส|รายงาน|สภาพดัชนี|หมายเหตุ;"
   Else '"EQ_STATUS"
      sTableHead = "ประเภทเครื่องจักร|รหัส|รายงาน|สถานะเครื่องจักร|หมายเหตุ;"
   End If
   
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT2, 4, 15)
   
   If Trim$(mParam("OPTION_TYPE")) = "EQ_IND" Then
      sTableHead = "||คงคลัง|5|คิดเป็น%|4|คิดเป็น%|3|คิดเป็น%|2|คิดเป็น%|1|คิดเป็น%|0|คิดเป็น%|;"
   Else '"EQ_STATUS"
      sTableHead = "||คงคลัง|A|คิดเป็น%|B|คิดเป็น%|C|คิดเป็น%|D|คิดเป็น%|E|คิดเป็น%|F|คิดเป็น%|;"
   End If
   
   
   mVSP.TableBorder = tbBottom
   Call mVSP.AddTable(COLUMN_FORMAT2, "", sTableHead, pCol(), , , , , False)
   Call DrawLineVerticalSpecial(mVSP, pCol, COLUMN_FORMAT, 1, mVSP.currentY, mStartYHeader)
   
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
Dim RowCount As Long
Dim lngRowCount As Long, lngColCount As Long
Dim pData() As String, pDataReturn() As String
Dim i As Long
Dim strprint As String
Dim pCol() As Long
Dim sMsgThai As String
   GetData = False
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Trim$(mParam("OPTION_TYPE")) = "EQ_IND" Then
      If Not SASDAddVar(gSaSc, pSASD, "DATA_GROUP", "1") Then GoTo BEFORE_EXIT
   Else '"EQ_STATUS"
      If Not SASDAddVar(gSaSc, pSASD, "DATA_GROUP", "2") Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If mParam("EQ_TYPE_CODE_FROM") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", mParam("EQ_TYPE_CODE_FROM")) Then GoTo BEFORE_EXIT
   End If
   If mParam("EQ_TYPE_CODE_TO") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", mParam("EQ_TYPE_CODE_TO")) Then GoTo BEFORE_EXIT
   End If
   If mParam("ORG_ID") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "E1_RepEMSR123", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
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
   With mVSP
      Set mArray = New CgrdArray
      mArray.init (CONST_COL_COUNT)
      mArray.Clear
      
      lTOTAL_EQ = 0
      lTOTAL_IND_COUNT_5 = 0
      lTOTAL_IND_COUNT_4 = 0
      lTOTAL_IND_COUNT_3 = 0
      lTOTAL_IND_COUNT_2 = 0
      lTOTAL_IND_COUNT_1 = 0
      lTOTAL_IND_COUNT_0 = 0
      dTOTAL_PERCENT_5 = 0
      dTOTAL_PERCENT_4 = 0
      dTOTAL_PERCENT_3 = 0
      dTOTAL_PERCENT_2 = 0
      dTOTAL_PERCENT_1 = 0
      dTOTAL_PERCENT_0 = 0
      
      For i = 0 To RowCount - 1
         
         Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
         pData(CONST_EQ_TYPE_CODE) = pDataReturn(CONST_EQ_TYPE_CODE)
         pData(CONST_EQ_TYPE_NAME) = pDataReturn(CONST_EQ_TYPE_NAME)
         
'         pData(CONST_EQ_TOTAL) = Format_Number(pDataReturn(CONST_EQ_TOTAL), 0, True)
'         pData(CONST_IND_COUNT_5) = Format_Number(pDataReturn(CONST_IND_COUNT_5), 0, True)
'         pData(CONST_IND_COUNT_4) = Format_Number(pDataReturn(CONST_IND_COUNT_4), 0, True)
'         pData(CONST_IND_COUNT_3) = Format_Number(pDataReturn(CONST_IND_COUNT_3), 0, True)
'         pData(CONST_IND_COUNT_2) = Format_Number(pDataReturn(CONST_IND_COUNT_2), 0, True)
'         pData(CONST_IND_COUNT_1) = Format_Number(pDataReturn(CONST_IND_COUNT_1), 0, True)
'         pData(CONST_IND_COUNT_0) = Format_Number(pDataReturn(CONST_IND_COUNT_0), 0, True)

          pData(CONST_EQ_TOTAL) = Format_Number(pDataReturn(CONST_EQ_TOTAL), 0, True)
          If Trim$(pData(CONST_EQ_TOTAL)) <> "" Then
             lEQ = CLng(pData(CONST_EQ_TOTAL))
          Else
             lEQ = 0
          End If
          lTOTAL_EQ = lTOTAL_EQ + lEQ
          
          pData(CONST_IND_COUNT_5) = Format_Number(pDataReturn(CONST_IND_COUNT_5), 0, True)
          If Trim$(pData(CONST_IND_COUNT_5)) <> "" Then
             lIND_COUNT_5 = CLng(pData(CONST_IND_COUNT_5))
          Else
             lIND_COUNT_5 = 0
          End If
          lTOTAL_IND_COUNT_5 = lTOTAL_IND_COUNT_5 + lIND_COUNT_5
          
          pData(CONST_IND_COUNT_4) = Format_Number(pDataReturn(CONST_IND_COUNT_4), 0, True)
          If Trim$(pData(CONST_IND_COUNT_4)) <> "" Then
             lIND_COUNT_4 = CLng(pData(CONST_IND_COUNT_4))
          Else
             lIND_COUNT_4 = 0
          End If
          lTOTAL_IND_COUNT_4 = lTOTAL_IND_COUNT_4 + lIND_COUNT_4
          
          pData(CONST_IND_COUNT_3) = Format_Number(pDataReturn(CONST_IND_COUNT_3), 0, True)
          If Trim$(pData(CONST_IND_COUNT_3)) <> "" Then
             lIND_COUNT_3 = CLng(pData(CONST_IND_COUNT_3))
          Else
             lIND_COUNT_3 = 0
          End If
          lTOTAL_IND_COUNT_3 = lTOTAL_IND_COUNT_3 + lIND_COUNT_3
          
          pData(CONST_IND_COUNT_2) = Format_Number(pDataReturn(CONST_IND_COUNT_2), 0, True)
          If Trim$(pData(CONST_IND_COUNT_2)) <> "" Then
             lIND_COUNT_2 = CLng(pData(CONST_IND_COUNT_2))
          Else
             lIND_COUNT_2 = 0
          End If
          lTOTAL_IND_COUNT_2 = lTOTAL_IND_COUNT_2 + lIND_COUNT_2
          
          pData(CONST_IND_COUNT_1) = Format_Number(pDataReturn(CONST_IND_COUNT_1), 0, True)
          If Trim$(pData(CONST_IND_COUNT_1)) <> "" Then
             lIND_COUNT_1 = CLng(pData(CONST_IND_COUNT_1))
          Else
             lIND_COUNT_1 = 0
          End If
          lTOTAL_IND_COUNT_1 = lTOTAL_IND_COUNT_1 + lIND_COUNT_1
          
          pData(CONST_IND_COUNT_0) = Format_Number(pDataReturn(CONST_IND_COUNT_0), 0, True)
          If Trim$(pData(CONST_IND_COUNT_0)) <> "" Then
             lIND_COUNT_0 = CLng(pData(CONST_IND_COUNT_0))
          Else
             lIND_COUNT_0 = 0
          End If
          lTOTAL_IND_COUNT_0 = lTOTAL_IND_COUNT_0 + lIND_COUNT_0
          
          If lEQ <> 0 Then
            dPERCENT_5 = (100 * lIND_COUNT_5) / lEQ
            dPERCENT_4 = (100 * lIND_COUNT_4) / lEQ
            dPERCENT_3 = (100 * lIND_COUNT_3) / lEQ
            dPERCENT_2 = (100 * lIND_COUNT_2) / lEQ
            dPERCENT_1 = (100 * lIND_COUNT_1) / lEQ
            dPERCENT_0 = (100 * lIND_COUNT_0) / lEQ
          Else
            dPERCENT_5 = 0
            dPERCENT_4 = 0
            dPERCENT_3 = 0
            dPERCENT_2 = 0
            dPERCENT_1 = 0
            dPERCENT_0 = 0
          End If
         
          pData(CONST_PERCENT_5) = Format_Number(CStr(dPERCENT_5), 2, True)
          pData(CONST_PERCENT_4) = Format_Number(CStr(dPERCENT_4), 2, True)
          pData(CONST_PERCENT_3) = Format_Number(CStr(dPERCENT_3), 2, True)
          pData(CONST_PERCENT_2) = Format_Number(CStr(dPERCENT_2), 2, True)
          pData(CONST_PERCENT_1) = Format_Number(CStr(dPERCENT_1), 2, True)
          pData(CONST_PERCENT_0) = Format_Number(CStr(dPERCENT_0), 2, True)
          pData(CONST_REMARK) = pDataReturn(CONST_REMARK)
         mArray.Add pData()
         
      Next i
      
      'OldDoh_no = Left$(mArray(1, CONST_DOH_NO), 2)
      .TableBorder = tbNone
      .EndDoc
   
   End With
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Private Function Operate(blnPreview As Boolean, Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long
Dim pmachine As String
Dim sTableHead As String

   Operate = False
'''   '''ReDim mSumTotal(CONST_ASSET_FORWARD To CONST_SUM_DEPREC) As Double

   If Not GetData(Errcode) Then Exit Function


   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT


      flaglastrec = False
      mYear = mParam("BUDGET_YEAR")
      yy = Right$(mYear, 2)
'===============startdoc===========================
      .StartDoc
      .TableBorder = tbAll
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12
      .FontBold = G_FONTBOLDDETAIL
      For i = 1 To mArray.ItemCount

            strprint = mArray(i, CONST_EQ_TYPE_NAME) & "|" & _
                       mArray(i, CONST_EQ_TYPE_CODE) & "|" & _
                       mArray(i, CONST_EQ_TOTAL) & "|" & _
                       mArray(i, CONST_IND_COUNT_5) & "|" & _
                       mArray(i, CONST_PERCENT_5) & "|" & _
                       mArray(i, CONST_IND_COUNT_4) & "|" & _
                       mArray(i, CONST_PERCENT_4) & "|" & _
                       mArray(i, CONST_IND_COUNT_3) & "|" & _
                       mArray(i, CONST_PERCENT_3) & "|" & _
                       mArray(i, CONST_IND_COUNT_2) & "|" & _
                       mArray(i, CONST_PERCENT_2) & "|" & _
                       mArray(i, CONST_IND_COUNT_1) & "|" & _
                       mArray(i, CONST_PERCENT_1) & "|" & _
                       mArray(i, CONST_IND_COUNT_0) & "|" & _
                       mArray(i, CONST_PERCENT_0) & "|" & _
                       mArray(i, CONST_REMARK) & ";" 'หมายเหตุ
            .TableBorder = tbAll
            'if i =  mArray.ItemCount then
            Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
            .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
  
      Next i
      
      If lTOTAL_EQ <> 0 Then
        dTOTAL_PERCENT_5 = (100 * lTOTAL_IND_COUNT_5) / lTOTAL_EQ
        dTOTAL_PERCENT_4 = (100 * lTOTAL_IND_COUNT_4) / lTOTAL_EQ
        dTOTAL_PERCENT_3 = (100 * lTOTAL_IND_COUNT_3) / lTOTAL_EQ
        dTOTAL_PERCENT_2 = (100 * lTOTAL_IND_COUNT_2) / lTOTAL_EQ
        dTOTAL_PERCENT_1 = (100 * lTOTAL_IND_COUNT_1) / lTOTAL_EQ
        dTOTAL_PERCENT_0 = (100 * lTOTAL_IND_COUNT_0) / lTOTAL_EQ
      Else
        dTOTAL_PERCENT_5 = 0
        dTOTAL_PERCENT_4 = 0
        dTOTAL_PERCENT_3 = 0
        dTOTAL_PERCENT_2 = 0
        dTOTAL_PERCENT_1 = 0
        dTOTAL_PERCENT_0 = 0
      End If
      
      dTOTAL_PERCENT_5 = Format_Number(CStr(dTOTAL_PERCENT_5), 2, True)
      dTOTAL_PERCENT_4 = Format_Number(CStr(dTOTAL_PERCENT_4), 2, True)
      dTOTAL_PERCENT_3 = Format_Number(CStr(dTOTAL_PERCENT_3), 2, True)
      dTOTAL_PERCENT_2 = Format_Number(CStr(dTOTAL_PERCENT_2), 2, True)
      dTOTAL_PERCENT_1 = Format_Number(CStr(dTOTAL_PERCENT_1), 2, True)
      dTOTAL_PERCENT_0 = Format_Number(CStr(dTOTAL_PERCENT_0), 2, True)
            
      strprint = "ผลรวม" & "|" & _
                 "" & "|" & _
                 lTOTAL_EQ & "|" & _
                 lTOTAL_IND_COUNT_5 & "|" & _
                 Format_Number(dTOTAL_PERCENT_5) & "|" & _
                 lTOTAL_IND_COUNT_4 & "|" & _
                 Format_Number(dTOTAL_PERCENT_4) & "|" & _
                 lTOTAL_IND_COUNT_3 & "|" & _
                 Format_Number(dTOTAL_PERCENT_3) & "|" & _
                 lTOTAL_IND_COUNT_2 & "|" & _
                 Format_Number(dTOTAL_PERCENT_2) & "|" & _
                 lTOTAL_IND_COUNT_1 & "|" & _
                 Format_Number(dTOTAL_PERCENT_1) & "|" & _
                 lTOTAL_IND_COUNT_0 & "|" & _
                 Format_Number(dTOTAL_PERCENT_0) & "|" & _
                 "" & ";" 'หมายเหตุ
      .TableBorder = tbAll
      Call .AddTable(SUMTOTAL_FORMAT, "", strprint, pCol(), , , , , , True)
      .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY

      FlagLastrow = True
      If mArray.ItemCount > 0 Then
         '''Call Print_Sum_Total
      End If
      flaglastrec = True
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

Private Sub PrintDetailButtom()
On Error GoTo ErrHandle

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim strFormat As String

   mVSP.FreeLine
   mVSP.TableBorder = tbNone
   
   If Trim$(mParam("OPTION_TYPE")) = "EQ_IND" Then
      sTableHead = "คำอธิบาย สภาพดัชนี|สภาพ 5 = เครื่องจักรใหม่,|สภาพ 4 = เครื่องจักรอยู่ในสภาพใช้งานได้ดี,|สภาพ 3 = เครื่องจักรอยู่ในสภาพใช้งานได้แต่ต้องซ่อมบำรุง(Minor Repair);"
      Call mVSP.AddTable(DETAIL_BOTTOM_FORMAT, "", sTableHead, pCol(), , , , , False)
      sTableHead = "|สภาพ 2 = ต้องซ่อมใหญ่(Major Repair),|สภาพ 1 = ต้องซ่อมปรับปรุงสภาพทั้งคัน,|สภาพ 0 = จำหน่าย;"
      Call mVSP.AddTable(DETAIL_BOTTOM_FORMAT, "", sTableHead, pCol(), , , , , False)
   Else '"EQ_STATUS"
      sTableHead = "คำอธิบาย สถานะเครื่องจักรกล|สถานะ A = อยู่ระหว่างเช่าใช้งาน,|สถานะ B = อยู่ระหว่างซ่อมในโรงงาน,|สถานะ C = อยู่ระหว่างรอการเช่าใช้งาน;"
      Call mVSP.AddTable(DETAIL_BOTTOM_FORMAT2, "", sTableHead, pCol(), , , , , False)
      sTableHead = "|สถานะ D = เสนออนุมัติจำหน่ายและรออนุมัติ,|สถานะ E = อนุมัติจำหน่ายแล้ว,|สถานะ F = อยู่ระหว่าง Lock เครื่องจักร;"
      Call mVSP.AddTable(DETAIL_BOTTOM_FORMAT2, "", sTableHead, pCol(), , , , , False)
   End If
   
   
      
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetailButtom")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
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
   'mVSP.Text = "ผู้พิมพ์ : " & gUserName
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

'
'Public Function Format_DohId(ByVal pData As String) As String
'On Error GoTo ErrHandle
'
'   If Len(pData) = 14 Then
'         '"##-#####-####-##-#"
'         Format_DohId = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 5) & "-" & Mid(pData, 8, 4) & "-" & Mid(pData, 12, 2) & "-" & Mid(pData, 14, 1)
'
'   Else
''      Format_DohId = Replace(pData, "-", "")
'      Format_DohId = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 5) & "-" & Mid(pData, 8, 4) & "-" & Mid(pData, 12, 2) '& "-" & Mid(pData, 14, 1)
'   End If
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "Format_DohId")
'   Err.Raise gErrhandler.LastErrNo, "Format_DohId", gErrhandler.LastErrMsg
'End Function

Private Sub Sum_Total(Index As Long)
On Error GoTo ErrHandle

'''''   mSumTotal(CONST_ASSET_FORWARD) = mSumTotal(CONST_ASSET_FORWARD) + Format(mArray(index, CONST_ASSET_FORWARD), "###0.00")
'''''   mSumTotal(CONST_ASSET_OF_YEAR) = mSumTotal(CONST_ASSET_OF_YEAR) + Format(mArray(index, CONST_ASSET_OF_YEAR), "###0.00")
'''''   mSumTotal(CONST_SUM_ASSET) = mSumTotal(CONST_SUM_ASSET) + Format(mArray(index, CONST_SUM_ASSET), "###0.00")
'''''   mSumTotal(CONST_DEPREC_FORWARD) = mSumTotal(CONST_DEPREC_FORWARD) + Format(mArray(index, CONST_DEPREC_FORWARD), "###0.00")
'''''   mSumTotal(CONST_DEPREC_VALUE) = mSumTotal(CONST_DEPREC_VALUE) + Format(mArray(index, CONST_DEPREC_VALUE), "###0.00")
'''''   mSumTotal(CONST_DEPREC_ACCR) = mSumTotal(CONST_DEPREC_ACCR) + Format(mArray(index, CONST_DEPREC_ACCR), "###0.00")
'''''   mSumTotal(CONST_SUM_DEPREC) = mSumTotal(CONST_SUM_DEPREC) + Format(mArray(index, CONST_SUM_DEPREC), "###0.00")
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Sum_Total")
   Err.Raise gErrhandler.LastErrNo, "Sum_Total", gErrhandler.LastErrMsg
End Sub

Private Sub Print_Sum_Total()
On Error GoTo ErrHandle
Dim strprintSum As String
Dim pCol() As Long
Dim cRow As String

'''''      If FlagLastrow = True Then
'''''         cRow = Row_id
'''''      Else
'''''         cRow = Row_id - 1
'''''      End If
'''''
''''''      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'''''
'''''      strprintSum = "รวมรหัสเครื่องจักร " & OldDoh_no & " มีเครื่องจักร " & Format(cRow, "#,##0") & " เครื่อง/คัน" & "|" & _
'''''                    Format(mSumTotal(CONST_ASSET_FORWARD), "#,##0.00") & "|" & _
'''''                    Format(mSumTotal(CONST_ASSET_OF_YEAR), "#,##0.00") & "|" & _
'''''                    Format(mSumTotal(CONST_SUM_ASSET), "#,##0.00") & "|" & _
'''''                    Format(mSumTotal(CONST_DEPREC_FORWARD), "#,##0.00") & "|" & _
'''''                    Format(mSumTotal(CONST_DEPREC_VALUE), "#,##0.00") & "|" & _
'''''                    Format(mSumTotal(CONST_DEPREC_ACCR), "#,##0.00") & "|" & _
'''''                    Format(mSumTotal(CONST_SUM_DEPREC), "#,##0.00") & "|;"
'''''      Call mVSP.AddTable(SUMTOTAL_FORMAT, "", strprintSum, pCol(), , , , , , True)
'''''     mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
'''''
'''''     mLastYofPage = mVSP.currentY
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Sum_Total")
   Err.Raise gErrhandler.LastErrNo, "Print_Sum_Total", gErrhandler.LastErrMsg
End Sub

Private Sub Clear_mSumTotal()
On Error GoTo ErrHandle
   
'''''      mSumTotal(CONST_ASSET_FORWARD) = 0
'''''      mSumTotal(CONST_ASSET_OF_YEAR) = 0
'''''      mSumTotal(CONST_SUM_ASSET) = 0
'''''      mSumTotal(CONST_DEPREC_FORWARD) = 0
'''''      mSumTotal(CONST_DEPREC_VALUE) = 0
'''''      mSumTotal(CONST_DEPREC_ACCR) = 0
'''''      mSumTotal(CONST_SUM_DEPREC) = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_mSumTotal")
   Err.Raise gErrhandler.LastErrNo, "Clear_mSumTotal", gErrhandler.LastErrMsg
End Sub
