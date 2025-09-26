VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR602"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements ClsReport
Private Const MODULE_NAME = "clsRptEMSR602"
Private Const SCREEN_ID = "EMSR602"
Private Const TITLE_NAME = " รายงานสรุปวงเงินค่าอะไหล่ / พัสดุ ที่ดำเนินการแล้ว "
Private Const TITLE_NAME2 = "ประจำปีงบประมาณ "
Private Const C_ORIENTATION = orPortrait

Private Const C_HEAD_FILE_FORMAT As String = "<20|^60|>20" & VSP_NEW_LINE
Private Const COLUMN_FORMAT  As String = "^10|^30|^15|^15|^15" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "^10|<30|>15|>15|>15" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 6
Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_NAME = 2
Private Const CONST_TOTAL_DEAL = 3
Private Const CONST_TOTAL_QUOTATION = 4
Private Const CONST_SUM_TOTAL = 5

Private mOverleyY As Double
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

   
   Set mCgrdArray = New CgrdArray
   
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
   Dim strYear As String
   Dim strDate As String
   Dim strType As String
   Dim strCondition As String
   Dim pCol() As Long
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
      mOverleyY = .currentY
   

      If gCurrBudgetType = "F" Then
         strbudgetname = gBudgetType.NonGov_Desc
      ElseIf gCurrBudgetType = "B" Then
         strbudgetname = gBudgetType.Gov_Desc
      End If
      
      strCondition = vbCrLf & "เงื่อนไข : " & strbudgetname & " , ประเภทการขอซื้อ/จ้าง : " & strType
 
      If frmEMSS614.mskOrgId(0).Text <> gConstOrgFormat And frmEMSS614.mskOrgId(5).Text <> gConstOrgFormat Then
         strCondition = strCondition & " ศูนย์เครื่องจักรกล ตั้งแต่ " & frmEMSS614.mskOrgId(0).Text & " : " & frmEMSS614.txtOrgDesc(0).Text & _
                        " ถึง " & frmEMSS614.mskOrgId(5).Text & " : " & frmEMSS614.txtOrgDesc(5).Text
      ElseIf frmEMSS614.mskOrgId(0).Text <> "" Then
         strCondition = strCondition & " ศูนย์เครื่องจักรกล " & frmEMSS614.mskOrgId(0).Text & " : " & frmEMSS614.txtOrgDesc(0).Text
      End If
      
      If frmEMSS614.mskDate(6).Text <> gConstMskDate And frmEMSS614.mskDate(7).Text <> gConstMskDate Then
         strCondition = strCondition & ", วันที่ " & frmEMSS614.mskDate(6).Text & " ถึง " & frmEMSS614.mskDate(7).Text
      End If
      
      
      Call PrintHeaderGlobal(mvsp, TITLE_NAME, TITLE_NAME2 & Space$(1) & Space$(1) & strYear, strDate, , , , , , strCondition)
    
      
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
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT                  'รหัสอ้างอิงหน่วยงาน
   
   If mParam("FROM_ORG_CODE") <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_CODE", mParam("FROM_ORG_CODE")) Then GoTo BEFORE_EXIT                  'รหัสอ้างอิงหน่วยงาน
   End If

   If mParam("TO_ORG_CODE") <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "TO_ORG_CODE", mParam("TO_ORG_CODE")) Then GoTo BEFORE_EXIT                  'รหัสอ้างอิงหน่วยงาน
   End If

   
   
   
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'   rcode = gSASc.CallService("E6_RepEMSR602", pSASD, 360)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_RepEMSR602" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      Call EndProgram
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_RepEMSR602", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSASc, rcode, Errcode) Then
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
               
         pData(CONST_ORG_ID) = pDataReturn(0)
         pData(CONST_ORG_CODE) = pDataReturn(1)
         pData(CONST_ORG_NAME) = pDataReturn(2)
         pData(CONST_TOTAL_DEAL) = val(pDataReturn(3))
         pData(CONST_TOTAL_QUOTATION) = val(pDataReturn(4))
         pData(CONST_SUM_TOTAL) = val(pData(CONST_TOTAL_DEAL)) + val(pData(CONST_TOTAL_QUOTATION))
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
         
         ReDim SUM_TOTAL(CONST_TOTAL_DEAL To CONST_SUM_TOTAL) As Double
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         
         
         .TableBorder = tbAll
         
            For i = 1 To mCgrdArray.ItemCount
               strprint = mCgrdArray(i, CONST_ORG_CODE) & "|" & _
                           mCgrdArray(i, CONST_ORG_NAME) & "|" & _
                           Format(mCgrdArray(i, CONST_TOTAL_DEAL), "#,##0.00") & "|" & _
                           Format(mCgrdArray(i, CONST_TOTAL_QUOTATION), "#,##0.00") & "|" & _
                           Format(mCgrdArray(i, CONST_SUM_TOTAL), "#,##0.00") & VSP_NEW_LINE
   
               Call mvsp.AddTable(DETAIL_FORMAT, "", strprint, pCol())
               Call sumtotal(i)
            Next i
         If mCgrdArray.ItemCount > 0 Then
            Call PrintSumTotal
         End If
         flagLastRec = True
                  
         .EndDoc
         
         Call PrintOverlayPageNo(mvsp, , mOverleyY)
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
Dim strfontsize As String

   strfontsize = mvsp.FontSize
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
   mvsp.FontSize = strfontsize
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

   If Not mblnPrintHeader Then Exit Sub

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = G_FONTBOLDHEADER
   
   sTableHead = "รหัส|ศูนย์เครื่องจักรกล|ตกลงราคา|สอบราคา|รวม||" & VSP_NEW_LINE
   Call mvsp.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   
   mvsp.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub sumtotal(Index As Long)
On Error GoTo ErrHandle

   SUM_TOTAL(CONST_TOTAL_DEAL) = SUM_TOTAL(CONST_TOTAL_DEAL) + Format(mCgrdArray(Index, CONST_TOTAL_DEAL), "###0.00")
   SUM_TOTAL(CONST_TOTAL_QUOTATION) = SUM_TOTAL(CONST_TOTAL_QUOTATION) + Format(mCgrdArray(Index, CONST_TOTAL_QUOTATION), "###0.00")
   SUM_TOTAL(CONST_SUM_TOTAL) = SUM_TOTAL(CONST_SUM_TOTAL) + Format(mCgrdArray(Index, CONST_SUM_TOTAL), "###0.00")
   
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
   strformat = "0|>!40|>!15|>!15|>!15" & VSP_NEW_LINE
   strprint = "|รวม|" & Format(SUM_TOTAL(CONST_TOTAL_DEAL), "#,##0.00") & "|" & _
               Format(SUM_TOTAL(CONST_TOTAL_QUOTATION), "#,##0.00") & "|" & _
               Format(SUM_TOTAL(CONST_SUM_TOTAL), "#,##0.00") & VSP_NEW_LINE
   Call mvsp.AddTable(strformat, "", strprint, pCol())
   Call DrawLineHorizonSpecial(mvsp, pCol, strformat, 3, 5)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSumTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintSumTotal", gErrhandler.LastErrMsg
End Sub
