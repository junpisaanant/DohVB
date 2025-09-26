VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR601"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements ClsReport
Private Const MODULE_NAME = "clsRptEMSR601"
Private Const SCREEN_ID = "EMSR601"
Private Const TITLE_NAME = " รายงานสรุปการจัดซื้อ / จัดจ้าง "
Private Const TITLE_NAME2 = "ประจำปีงบประมาณ "
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<40|<37|>23" & VSP_NEW_LINE
Private Const COLUMN_FORMAT  As String = "^8|^10|^10|^10|^10|^40" & VSP_NEW_LINE
Private Const COLUMN_FORMAT1  As String = "^8|^10|^10|^10|^10|^10|^10|^10|^10" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "^8|>10|>10|>10|>10|>10|>10|>10|>10" & VSP_NEW_LINE


Private Const CONST_COL_COUNT = 12
Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_SUB_CODE = 2
Private Const CONST_ORG_NAME = 3
Private Const CONST_COUNT_104 = 4
Private Const CONST_COUNT_101 = 5
Private Const CONST_COUNT_128 = 6
Private Const CONST_COUNT_128_1 = 7
Private Const CONST_OPERATE_101 = 8
Private Const CONST_OPERATE_128 = 9
Private Const CONST_OPERATE_1281 = 10
Private Const CONST_OPERATE_TOT = 11


Private mCgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long

Dim SUM_TOTAL() As Double
Dim RowCount As Long
Dim rcode As Long
Dim pData() As String
Dim strprint As String
Dim pDataReturn() As String
Dim flagLastRec As Boolean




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
   
'   Set mcgrdArray = RHS
'   mcgrdArray.Init (CONST_COL_COUNT)
   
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
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   
'   Set mcgrdArray = New CgrdArray
   
   If Not Operate(Errcode) Then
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
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function


Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

      If flagLastRec = True Then
         mvsp.CancelPrintFile = False
      Else
         mvsp.CancelPrintFile = True
      End If
      
      Call printfooter
      
      mvsp.CancelPrintFile = False
   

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
   Dim strbudgetname As String
   Dim strMonthName As String
   Dim strYear As String
   Dim strDate As String
   Dim strType As String
   
   Dim strOrgCodeFrom As String
   Dim strOrgNameFrom As String
   Dim strOrgCodeTo As String
   Dim strOrgNameTo As String
   Dim strOrgCondition As String
   Dim strCondition As String
   Dim strDateCondition As String
   Dim strDateFrom As String
   Dim strdateTo As String
   
   Dim pCol() As Long
   Dim strformat As String
   With mvsp
      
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

      strType = frmEMSS614.cbotype.Text
      strYear = frmEMSS614.txtyear(0).Text
      
      .TableBorder = tbNone
      
      
      .FontName = G_FONTNAMETOP
      strDate = GetServerUserDate(True)
      
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME & "|" & VSP_NEW_LINE, pCol)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME2 & Space$(1) & Space$(1) & strYear & "|" & "วันที่พิมพ์ : " & strDate & VSP_NEW_LINE, pCol)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 1)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
      
      
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE

      If gCurrBudgetType = "F" Then
         strbudgetname = gBudgetType.NonGov_Desc
      ElseIf gCurrBudgetType = "B" Then
         strbudgetname = gBudgetType.Gov_Desc
      End If
      strformat = "<90|>10" & VSP_NEW_LINE
      'Call .AddTable(strformat, "", "ชื่อหน่วยงาน : " & gUser.Org_FullName & "|" & ";", pCol)
      
      strOrgCodeFrom = mParam("FROM_ORG_FULL_CODE")
      strOrgNameFrom = mParam("FROM_ORG_FULL_NAME")
      strOrgCodeTo = mParam("TO_ORG_FULL_CODE")
      strOrgNameTo = mParam("TO_ORG_FULL_NAME")
      strOrgCondition = ""
      
      If strOrgCodeFrom <> "" And strOrgCodeTo <> "" Then
         strOrgCondition = "ศูนย์เครื่องจักรกล " & " จาก " & strOrgCodeFrom & " : " & strOrgNameFrom & _
                           "  ถึง   " & strOrgCodeTo & " : " & strOrgNameTo & " , "
      ElseIf strOrgCodeFrom <> "" Then
          strOrgCondition = "ศูนย์เครื่องจักรกล " & strOrgCodeFrom & " : " & strOrgNameFrom & " , "
      End If
      
      strDateFrom = mParam("REPORT_DATE_FR")
      strdateTo = mParam("REPORT_DATE_TO")
      If strDateFrom <> "" And strdateTo <> "" Then
         strDateCondition = ", วันที่ " & ThaiDate(strDateFrom) & " ถึง " & ThaiDate(strdateTo)
      End If
      
      strCondition = vbCrLf & "เงื่อนไข : " & strOrgCondition & strbudgetname & " , " & vbCrLf & " ประเภทการขอซื้อ/จ้าง :" & strType & strDateCondition & "|" & "หน่วยนับ : ใบ" & VSP_NEW_LINE
      Call .AddTable(strformat, "", strCondition, pCol)
      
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




Private Function GetData(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim lngRowCount As Long, lngColCount As Long
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim sData As String
   GetData = False


   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", mParam("BUDGET_TYPE")) Then GoTo BEFORE_EXIT        'รหัสประเภทเงิน
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT        'ปีงบประมาณ
   If Not SASDAddVar(gSASc, pSASD, "REPORT_DATE_FR", mParam("REPORT_DATE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REPORT_DATE_TO", mParam("REPORT_DATE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", mParam("SERVICE_OPTION")) Then GoTo BEFORE_EXIT  'ประเภทการขอซื้อ/จ้าง
   

   If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_CODE", mParam("FROM_ORG_CODE")) Then GoTo BEFORE_EXIT                  'รหัสอ้างอิงหน่วยงาน
   If Not SASDAddVar(gSASc, pSASD, "TO_ORG_CODE", mParam("TO_ORG_CODE")) Then GoTo BEFORE_EXIT                  'รหัสอ้างอิงหน่วยงาน

   If Not CallService(gSASc, "E6_RepEMSR601", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not modUtil.SASDShow_Return_Get(gSASc, rcode, Errcode) Then
      If Errcode <> "1004" Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
    ReDim pDataReturn(0 To CONST_COL_COUNT - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   
   sData = gSASc.SASDGetValue(rcode, row_count)
   RowCount = val(sData)
   Set mCgrdArray = New CgrdArray
   mCgrdArray.init (CONST_COL_COUNT)
   mCgrdArray.Clear

'   Output Data
      For i = 0 To RowCount - 1
         
         Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
        
         
         pData(CONST_ORG_CODE) = pDataReturn(1) & pDataReturn(2)
         pData(CONST_ORG_NAME) = pDataReturn(3)
         pData(CONST_COUNT_104) = val(pDataReturn(4))
         pData(CONST_COUNT_101) = val(pDataReturn(5))
         pData(CONST_COUNT_128) = val(pDataReturn(6))
         pData(CONST_COUNT_128_1) = val(pDataReturn(7))
         pData(CONST_OPERATE_101) = val(pData(CONST_COUNT_104)) - val(pData(CONST_COUNT_101))
         pData(CONST_OPERATE_128) = val(pData(CONST_COUNT_101)) - val(pData(CONST_COUNT_128))
         pData(CONST_OPERATE_1281) = val(pData(CONST_COUNT_128)) - val(pData(CONST_COUNT_128_1))
         pData(CONST_OPERATE_TOT) = val(pData(CONST_OPERATE_101)) + val(pData(CONST_OPERATE_128)) + val(pData(CONST_OPERATE_1281))
         mCgrdArray.Add pData()
         
      Next i
   
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long
Dim strformat As String
   Operate = False
   
       If Not GetData(Errcode) Then Exit Function

      With mvsp
      
         .MarginTop = G_MARGINTOP
         .MarginBottom = G_MARGINBOTTOM
         .MarginLeft = G_MARGINLEFT
         .MarginRight = G_MARGINRIGHT
         .Orientation = C_ORIENTATION
         .newlineSymbol = VSP_NEW_LINE
         .TableSep = VSP_TABLE_SEP
         
         m_PWidth = mvsp.PageWidth
         m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
         flagLastRec = False
'/////////////////////////////////StartDoc//////////////////////////////////////

         .StartDoc
         
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         ReDim SUM_TOTAL(CONST_COUNT_101 To CONST_OPERATE_TOT) As Double
         
         
         'row 1
         .TableBorder = tbAll
         For i = 1 To mCgrdArray.ItemCount
            strprint = Format_Org(mCgrdArray(i, CONST_ORG_CODE)) & "|" & _
                        mCgrdArray(i, CONST_COUNT_104) & "|" & _
                        mCgrdArray(i, CONST_COUNT_101) & "|" & _
                        mCgrdArray(i, CONST_COUNT_128) & "|" & _
                        mCgrdArray(i, CONST_COUNT_128_1) & "|" & _
                        mCgrdArray(i, CONST_OPERATE_101) & "|" & _
                        mCgrdArray(i, CONST_OPERATE_128) & "|" & _
                        mCgrdArray(i, CONST_OPERATE_1281) & "|" & _
                        mCgrdArray(i, CONST_OPERATE_TOT) & VSP_NEW_LINE
         
            Call mvsp.AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
            Call sumtotal(i)
            
            
         Next i
         If mCgrdArray.ItemCount > 0 Then
            Call PrintSumTotal
         End If
         flagLastRec = True
         
         .EndDoc
         Call PrintOverlayPageNo(mvsp, , 0)
'///////////////////////////////  EndDoc  ///////////////////////////////////
      End With
   
   Operate = True


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub printfooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String

   mvsp.FontName = G_FONTNAMEBOTTOM
   mvsp.FontSize = G_FONTSIZEBOTTOM
   mvsp.FontBold = G_FONTBOLDBOTTOM
   yy = mvsp.currentY
   XX = mvsp.currentX
   mvsp.currentX = mvsp.MarginLeft
   mvsp.currentY = mvsp.PageHeight - mvsp.MarginBottom + 50
   mvsp.DrawLine mvsp.MarginLeft, mvsp.currentY, mvsp.PageWidth - mvsp.MarginRight, mvsp.currentY
   mvsp.TextAlign = taLeftMiddle
   mvsp.Text = "รหัสรายงาน : " & SCREEN_ID
   mvsp.TextAlign = taCenterMiddle
   mvsp.Text = "กรมทางหลวง"
   mvsp.TextAlign = taRightMiddle
   mvsp.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mvsp.currentX = XX
   mvsp.currentY = yy
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim mYY As Double
Dim mYY2 As Double
Dim i As Long
   If Not mblnPrintHeader Then Exit Sub

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbNone
   mvsp.FontName = G_SRH_FONTNAMEHEADER
   mvsp.FontSize = G_SRH_FONTSIZEHEADER
   mvsp.FontBold = G_SRH_FONTBOLDHEADER
   mYY = mvsp.currentY
   Call DrawLineHorizonSpecial(mvsp, pCol, COLUMN_FORMAT, 1, 6)
   sTableHead = "รหัสหน่วยงาน|จำนวนใบเบิก |ดำเนินการจัดซื้อ |ออกใบสั่งซื้อ |ส่งของ / ตรวจรับ|อยู่ระหว่างดำเนินการ" & VSP_NEW_LINE
   Call mvsp.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   Call DrawLineHorizonSpecial(mvsp, pCol, COLUMN_FORMAT, 6, 6)
   mYY2 = mvsp.currentY
   sTableHead = "| |(พ.1-01)|(พ.1-28)||รอดำเนินการจัดซื้อ|รอออกใบสั่งซื้อ|รอส่งของ / ตรวจรับ|รวม" & VSP_NEW_LINE
   Call mvsp.AddTable(COLUMN_FORMAT1, "", sTableHead, pCol(), , , , , False)
   Call DrawLineHorizonSpecial(mvsp, pCol, COLUMN_FORMAT, 1, 6)
   For i = 1 To 6
      Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT, i, mvsp.currentY, mYY)
   Next i
   Call mvsp.DrawLine(mvsp.PageWidth - mvsp.MarginRight, mvsp.currentY, mvsp.PageWidth - mvsp.MarginRight, mYY)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT1, 7, mvsp.currentY, mYY2)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT1, 8, mvsp.currentY, mYY2)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT1, 9, mvsp.currentY, mYY2)
   
   mvsp.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub sumtotal(Index As Long)
On Error GoTo ErrHandle

   'SUM_TOTAL(CONST_COUNT_104) = SUM_TOTAL(CONST_COUNT_104) + Format(mcgrdArray(Index, CONST_COUNT_104), "###0")
   SUM_TOTAL(CONST_COUNT_101) = SUM_TOTAL(CONST_COUNT_101) + Format(mCgrdArray(Index, CONST_COUNT_101), "###0")
   SUM_TOTAL(CONST_COUNT_128) = SUM_TOTAL(CONST_COUNT_128) + Format(mCgrdArray(Index, CONST_COUNT_128), "###0")
   SUM_TOTAL(CONST_COUNT_128_1) = SUM_TOTAL(CONST_COUNT_128_1) + Format(mCgrdArray(Index, CONST_COUNT_128_1), "###0")
   SUM_TOTAL(CONST_OPERATE_101) = SUM_TOTAL(CONST_OPERATE_101) + Format(mCgrdArray(Index, CONST_OPERATE_101), "###0")
   SUM_TOTAL(CONST_OPERATE_128) = SUM_TOTAL(CONST_OPERATE_128) + Format(mCgrdArray(Index, CONST_OPERATE_128), "###0")
   SUM_TOTAL(CONST_OPERATE_1281) = SUM_TOTAL(CONST_OPERATE_1281) + Format(mCgrdArray(Index, CONST_OPERATE_1281), "###0")
   SUM_TOTAL(CONST_OPERATE_TOT) = SUM_TOTAL(CONST_OPERATE_TOT) + Format(mCgrdArray(Index, CONST_OPERATE_TOT), "###0")
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumTotal")
   Err.Raise gErrhandler.LastErrNo, "SumTotal", gErrhandler.LastErrMsg
End Sub

Private Sub PrintSumTotal()
On Error GoTo ErrHandle
Dim strprint As String
Dim strformat As String
Dim pCol() As Long

   mvsp.TableBorder = tbNone
   strformat = "0|>!18|>!10|>!10|>!10|>!10|>!10|>!10|>!10" & VSP_NEW_LINE
   strprint = "|รวม|" & SUM_TOTAL(CONST_COUNT_101) & "|" & _
               SUM_TOTAL(CONST_COUNT_128) & "|" & _
               SUM_TOTAL(CONST_COUNT_128_1) & "|" & _
               SUM_TOTAL(CONST_OPERATE_101) & "|" & _
               SUM_TOTAL(CONST_OPERATE_128) & "|" & _
               SUM_TOTAL(CONST_OPERATE_1281) & "|" & _
               SUM_TOTAL(CONST_OPERATE_TOT) & VSP_NEW_LINE
   Call mvsp.AddTable(strformat, "", strprint, pCol())
   Call DrawLineHorizonSpecial(mvsp, pCol, strformat, 3, 9)
      
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSumTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintSumTotal", gErrhandler.LastErrMsg
End Sub

