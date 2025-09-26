VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR603"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements ClsReport
Private Const MODULE_NAME = "clsRptEMSR603"
Private Const SCREEN_ID = "EMSR603"
Private Const TITLE_NAME = "รายงานทะเบียนใบสั่งซื้อ"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<30|^50|>20" & VSP_NEW_LINE
Private Const C_HEAD_FILE_FORMAT2 As String = "<80|>20" & VSP_NEW_LINE
Private Const COLUMN_FORMAT  As String = "^12|^9|^20|^12|^21|^7|^9|^10" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "<12|^9|<20|<12|<21|>7|<9|>10" & VSP_NEW_LINE

Private Const FULL_COLUMN_FORMAT As String = "^13.5|^10|^7|^9|^5|^4|^7|^8|^10|^6|^11|^10|^6|^11" & VSP_NEW_LINE
Private Const FULL_COLUMN_DETAIL_FORMAT As String = "^6|^7.5|^10|^7|^9|^5|^4|^7|^8|^5|^5|^6|^5|^6|^5|^5|^6|^5|^6" & VSP_NEW_LINE
Private Const FULL_DETAIL_FORMAT As String = "<6|^7.5|<10|<7|<9|>5|<4|>7|<8|<5|^5|^6|^5|<6|<5|^5|>6|^5|<6" & VSP_NEW_LINE
Private Const FULL_DETAIL_FORMAT1 As String = "<6|^7.5|<10|<7|>9|>5|<4|>7|<8|<5|^5|^6|^5|<6|<5|^5|>6|^5|<6" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 19
Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_NAME = 2
Private Const CONST_F128_NO = 3
Private Const CONST_F128_DATE = 4
Private Const CONST_SUPPLIER_NAME = 5
Private Const CONST_REQ_TYPE = 6
'จัดซื้อ
Private Const CONST_PART_CODE = 7
Private Const CONST_PART_NAME = 8
Private Const CONST_REPAIR_QUANTITY = 9
Private Const CONST_UNIT_SHORT_NAME = 10
Private Const CONST_REPAIR_PRICE = 11
'จัดจ้าง
Private Const CONST_DESCRIPTION = 12
Private Const CONST_UNIT = 13
Private Const CONST_SERVICE_QUANTITY = 14
Private Const CONST_SERVICE_PRICE = 15

Private Const CONST_VAT_TYPE = 16
Private Const CONST_VAT_RATE = 17
Private Const CONST_SUM_TOT_PRICE = 18

Private Const mstrTOT_VAT_RATE As String = "V"
Private Const mstrNON_VAT_RATE As String = "N"
Private Const mstrEXCLUDE_VAT_RATE As String = "E"

Private lngStartCurrentX As Double
Private lngStartCurrentY As Double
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

Private mChkReportFull As Boolean

Dim SUM_TOTAL() As Double
Dim RowCount As Long
Dim rcode As Long
Dim pData() As String
Dim strprint As String
Dim pDataReturn() As String
Dim oldF128_no As String
Dim mvat As Double
Dim mVAT_TYPE As String
Dim strorgname As String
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

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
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
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   
   Set mCgrdArray = New CgrdArray
   
   If Not Operate(errcode) Then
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
Dim tBorder As TableBorderSettings
Dim mfntB As Boolean
      mfntB = mvsp.FontBold
      tBorder = mvsp.TableBorder
      

      If flagLastRec = True Then
         mvsp.CancelPrintFile = False
      Else
         mvsp.CancelPrintFile = True
      End If
      
      Call printfooter

      mvsp.CancelPrintFile = False
     
      mvsp.FontBold = mfntB
      mvsp.TableBorder = tBorder
      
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
   Dim strdateFr As String
   Dim strdateTo As String
   Dim strYear As String
   Dim strDate As String
   Dim pCol() As Long
   
   Dim strOrgCodeFrom As String
   Dim strOrgNameFrom As String
   Dim strOrgCodeTo As String
   Dim strOrgNameTo As String
   Dim strOrgCondition As String
   Dim strReqType As String
     
     
   With mvsp
      
      blnFBold = .FontBold
      tblBorder = .TableBorder
      
      If Not mblnNewPage Then Exit Sub
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      Else
         lngStartCurrentX = mvsp.currentX
         lngStartCurrentY = mvsp.currentY
      End If

      mvsp.currentX = lngStartCurrentX
      mvsp.currentY = lngStartCurrentY


      strYear = mParam("BUDGET_YEAR")
      If mParam("FROM_DATE") <> "" Then
         If strdateFr = "" Then
            strdateFr = mParam("FROM_DATE")
         Else
            strdateFr = ""
         End If
         
         If strdateTo = "" Then
            strdateTo = mParam("TO_DATE")
         Else
            strdateTo = ""
         End If
      End If


      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP
      .TextAlign = taCenterTop
      .Text = TITLE_NAME & vbCrLf
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE

'
'      .TextAlign = taLeftTop
'      .Text = "ชื่อหน่วยงาน :  " & strorgname

      strDate = GetServerUserDate(True)
      .TextAlign = taRightTop
      .Text = "วันที่พิมพ์ : " & strDate & vbCrLf
      
'      .TextAlign = taRightTop
'      .Text = ""

      .TextAlign = taLeftTop
      If gCurrBudgetType = gBudgetType.NonGov_Code Then
         strbudgetname = gBudgetType.NonGov_Desc
      ElseIf gCurrBudgetType = gBudgetType.Gov_Code Then
         strbudgetname = gBudgetType.Gov_Desc
      End If
      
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
      
      If mParam("REQ_TYPE") <> "" Then
         If mParam("REQ_TYPE") = "1" Then
            strReqType = ", ประเภทการขอ จัดซื้อ"
         ElseIf mParam("REQ_TYPE") = "2" Then
            strReqType = ", ประเภทการขอ จัดจ้าง"
         End If
      End If
      
      If strYear = "" Then
         If strdateFr = gConstMskDate Or strdateFr = "" Then
            .Text = "เงื่อนไข : " & strOrgCondition & strbudgetname & strReqType & vbCrLf
         Else
            .Text = "เงื่อนไข : " & strOrgCondition & strbudgetname & ", ตั้งแต่วันที่ " & ThaiShortDate(strdateFr) & " ถึง " & ThaiShortDate(strdateTo) & strReqType & vbCrLf
         End If
      Else
         If strdateFr = gConstMskDate Or strdateFr = "" Then
            .Text = "เงื่อนไข : " & strOrgCondition & strbudgetname & ", ปีงบประมาณ  " & strYear & strReqType & vbCrLf
         Else
            .Text = "เงื่อนไข : " & strOrgCondition & strbudgetname & ", ปีงบประมาณ  " & strYear & ", ตั้งแต่วันที่ " & ThaiShortDate(strdateFr) & " ถึง " & ThaiShortDate(strdateTo) & strReqType & vbCrLf
         End If
      End If
      
      
      Call PrintHeader
      
      .CancelPrintFile = False

      .FontBold = blnFBold
      .TableBorder = tblBorder
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub




Private Function GetData(errcode As Long) As Boolean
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
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If mParam("BUDGET_YEAR") <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   End If
   If mParam("FROM_DATE") <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", mParam("FROM_DATE")) Then GoTo BEFORE_EXIT
   End If
   If mParam("TO_DATE") <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "TO_DATE", mParam("TO_DATE")) Then GoTo BEFORE_EXIT
   End If


   If mParam("FROM_ORG_CODE") <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_CODE", mParam("FROM_ORG_CODE")) Then GoTo BEFORE_EXIT                  'รหัสอ้างอิงหน่วยงาน
   End If

   If mParam("TO_ORG_CODE") <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "TO_ORG_CODE", mParam("TO_ORG_CODE")) Then GoTo BEFORE_EXIT                  'รหัสอ้างอิงหน่วยงาน
   End If

   If mParam("REQ_TYPE") <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", mParam("REQ_TYPE")) Then GoTo BEFORE_EXIT
   End If

   If mParam("CHK_FULL") <> "" Then
'      If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", mParam("REQ_TYPE")) Then GoTo BEFORE_EXIT
      If mParam("CHK_FULL") = 1 Then
         mChkReportFull = True
      Else
         mChkReportFull = False
      End If
   End If

   If Not CallService(gSASc, "E6_RepEMSR603", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   'Check data
    
   If Not SASDShow_Return_Get(gSASc, rcode, errcode) Then
      If errcode <> "1004" Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
   
   sData = gSASc.SASDGetValue(rcode, row_count)
   RowCount = val(sData)
   Set mCgrdArray = New CgrdArray
   mCgrdArray.init (CONST_COL_COUNT)
   mCgrdArray.Clear

'   Output Data
      For i = 0 To RowCount - 1
         
         Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
        
         pData(CONST_ORG_CODE) = pDataReturn(1)
         pData(CONST_ORG_NAME) = pDataReturn(2)
         pData(CONST_F128_NO) = pDataReturn(3)
         pData(CONST_F128_DATE) = pDataReturn(4)
         pData(CONST_SUPPLIER_NAME) = pDataReturn(5)
         pData(CONST_REQ_TYPE) = pDataReturn(6)
         If pData(CONST_REQ_TYPE) <> gFlagForRepair.Private Then
            'จัดซื้อ
            pData(CONST_PART_CODE) = pDataReturn(7)
            pData(CONST_PART_NAME) = pDataReturn(8)
            pData(CONST_REPAIR_QUANTITY) = pDataReturn(11)
            pData(CONST_UNIT_SHORT_NAME) = pDataReturn(12)
            pData(CONST_REPAIR_PRICE) = pDataReturn(13)
            pData(CONST_REPAIR_PRICE) = val(pData(CONST_REPAIR_PRICE)) * val(pData(CONST_REPAIR_QUANTITY))
      Else
            'จัดจ้าง
            pData(CONST_DESCRIPTION) = pDataReturn(14)
            pData(CONST_UNIT) = pDataReturn(15)
            pData(CONST_SERVICE_QUANTITY) = pDataReturn(16)
            pData(CONST_SERVICE_PRICE) = pDataReturn(17)
            pData(CONST_SERVICE_PRICE) = val(pData(CONST_SERVICE_PRICE)) * val(pData(CONST_SERVICE_QUANTITY))
      End If
         pData(CONST_VAT_TYPE) = pDataReturn(18)
         pData(CONST_VAT_RATE) = pDataReturn(19)
         
         
         mCgrdArray.Add pData()
         
      Next i
   
   strorgname = mCgrdArray(1, CONST_ORG_CODE)
   strorgname = strorgname & Space$(3) & mCgrdArray(1, CONST_ORG_NAME)
   
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long
Dim strformat As String
   Operate = False
   
       If Not GetData(errcode) Then Exit Function

      With mvsp
         .Orientation = C_ORIENTATION
         .MarginTop = G_MARGINTOP
         .MarginBottom = G_MARGINBOTTOM
         If Not mChkReportFull Then
            .MarginLeft = G_MARGINLEFT
            .MarginRight = G_MARGINRIGHT
         Else
            .MarginLeft = 150
            .MarginRight = 150
         End If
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
         ReDim SUM_TOTAL(CONST_SUM_TOT_PRICE) As Double
         
         
         'row 1
         .TableBorder = tbAll
         If mCgrdArray.ItemCount > 0 Then
            For i = 1 To mCgrdArray.ItemCount
            
               If oldF128_no <> mCgrdArray(i, CONST_F128_NO) Then
                  If i <> 1 Then
                     Call PrintTotal_and_VAT
                     SUM_TOTAL(CONST_SUM_TOT_PRICE) = 0
                  End If
                  strprint = mCgrdArray(i, CONST_F128_NO) & "|"
                  strprint = strprint & ThaiDate(mCgrdArray(i, CONST_F128_DATE)) & "|"
                  strprint = strprint & mCgrdArray(i, CONST_SUPPLIER_NAME) & "|"
               Else
                  strprint = "|||"
               End If
            
               '============*******จัดจ้าง*******============================
               If mCgrdArray(i, CONST_REQ_TYPE) = gFlagForRepair.Private Then
                  strprint = strprint & "|"
                  strprint = strprint & mCgrdArray(i, CONST_DESCRIPTION) & "|"
                  strprint = strprint & mCgrdArray(i, CONST_SERVICE_QUANTITY) & "|"
                  strprint = strprint & mCgrdArray(i, CONST_UNIT) & "|"
                  strprint = strprint & Format(mCgrdArray(i, CONST_SERVICE_PRICE), "#,##0.00")
               '==================sum =====================================
                  SUM_TOTAL(CONST_SUM_TOT_PRICE) = SUM_TOTAL(CONST_SUM_TOT_PRICE) + Format(val(mCgrdArray(i, CONST_SERVICE_PRICE)), "###0.00")
               Else
               '=============*****จัดซื้อ******===========================
                  strprint = strprint & mCgrdArray(i, CONST_PART_CODE) & "|"
                  strprint = strprint & mCgrdArray(i, CONST_PART_NAME) & "|"
                  strprint = strprint & mCgrdArray(i, CONST_REPAIR_QUANTITY) & "|"
                  strprint = strprint & mCgrdArray(i, CONST_UNIT_SHORT_NAME) & "|"
                  strprint = strprint & Format(mCgrdArray(i, CONST_REPAIR_PRICE), "#,##0.00")
               '==================sum =====================================
                  SUM_TOTAL(CONST_SUM_TOT_PRICE) = SUM_TOTAL(CONST_SUM_TOT_PRICE) + Format(val(mCgrdArray(i, CONST_REPAIR_PRICE)), "###0.00")
                  
               End If
               If mChkReportFull Then
                  strprint = strprint & "|||||||||||" & VSP_NEW_LINE
                  Call mvsp.AddTable(FULL_DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
               Else
                  strprint = strprint & VSP_NEW_LINE
                  Call mvsp.AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
               End If
               oldF128_no = mCgrdArray(i, CONST_F128_NO)
               mvat = mCgrdArray(i, CONST_VAT_RATE)
               mVAT_TYPE = mCgrdArray(i, CONST_VAT_TYPE)
            Next i
            Call PrintTotal_and_VAT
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
Dim mSize As Long
   mSize = mvsp.FontSize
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
   mvsp.FontSize = mSize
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
Dim msizeH As Long
Dim mfntB As String
Dim mYY As Double
Dim mYY2 As Double
Dim i As Long

   If Not mblnPrintHeader Then Exit Sub
   msizeH = mvsp.FontSize
   tbdTemp = mvsp.TableBorder
   mfntB = mvsp.FontBold
   mvsp.TableBorder = tbAll
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = G_FONTBOLDHEADER
   
   If mChkReportFull Then
   
      tbdTemp = mvsp.TableBorder
      mvsp.TableBorder = tbNone
      
      mYY = mvsp.currentY
      Call DrawLineHorizonSpecial(mvsp, pCol, FULL_COLUMN_FORMAT, 1, 14)
      '"               ^10           |^10                 |^15          |^5       |^10       |^10                      |^5                  |^20       |^10                             |^5       |^10" & VSP_NEW_LINE
      sTableHead = "ใบสั่งซื้อ / จ้าง| นามผู้ขาย /ผู้รับจ้าง|    หมาย    เลขพัสดุ|รายการสิ่งของ|จำนวน|หน่วยนับ|จำนวนเงิน|ประเภทเงิน| ใบส่งของผู้ขาย /ผู้รับจ้าง|  วันที่  กรรมการ|ใบส่งพัสดุ|เอกสารของผู้ขาย /ผู้จ้างขอรับเงิน| จำนวน เงิน|ส่งเบิก-จ่ายเงิน" & VSP_NEW_LINE
      Call mvsp.AddTable(FULL_COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False, True)
      
      Call DrawLineHorizonSpecial(mvsp, pCol, FULL_COLUMN_FORMAT, 1, 1)
      Call DrawLineHorizonSpecial(mvsp, pCol, FULL_COLUMN_FORMAT, 9, 9)
      Call DrawLineHorizonSpecial(mvsp, pCol, FULL_COLUMN_FORMAT, 11, 12)
      Call DrawLineHorizonSpecial(mvsp, pCol, FULL_COLUMN_FORMAT, 14, 14)
      
      mYY2 = mvsp.currentY
      '                "^4|^6      ||||||^5    |^5      ||^8      |^8          |^5    |^5      ||^4    |^6
      sTableHead = "เลขที่|ลงวันที่||||||||เลขที่|ลงวันที่|ตรวจรับ|ลงวันที่| นามผู้ รับของ|เลขที่|ลงวันที่||วันที่| นามผู้รับ เอกสาร" & VSP_NEW_LINE
      Call mvsp.AddTable(FULL_COLUMN_DETAIL_FORMAT, "", sTableHead, pCol(), , , , , False, True)
      
      Call DrawLineHorizonSpecial(mvsp, pCol, FULL_COLUMN_FORMAT, 1, 14)
      
      For i = 1 To 14
         Call DrawLineVerticalSpecial(mvsp, pCol, FULL_COLUMN_FORMAT, i, mvsp.currentY, mYY)
      Next i
      
      Call mvsp.DrawLine(mvsp.PageWidth - mvsp.MarginRight, mvsp.currentY, mvsp.PageWidth - mvsp.MarginRight, mYY)
      
      Call DrawLineVerticalSpecial(mvsp, pCol, FULL_COLUMN_DETAIL_FORMAT, 1, mvsp.currentY, mYY2)
      Call DrawLineVerticalSpecial(mvsp, pCol, FULL_COLUMN_DETAIL_FORMAT, 2, mvsp.currentY, mYY2)
      Call DrawLineVerticalSpecial(mvsp, pCol, FULL_COLUMN_DETAIL_FORMAT, 10, mvsp.currentY, mYY2)
      Call DrawLineVerticalSpecial(mvsp, pCol, FULL_COLUMN_DETAIL_FORMAT, 11, mvsp.currentY, mYY2)
      Call DrawLineVerticalSpecial(mvsp, pCol, FULL_COLUMN_DETAIL_FORMAT, 13, mvsp.currentY, mYY2)
      Call DrawLineVerticalSpecial(mvsp, pCol, FULL_COLUMN_DETAIL_FORMAT, 14, mvsp.currentY, mYY2)
      Call DrawLineVerticalSpecial(mvsp, pCol, FULL_COLUMN_DETAIL_FORMAT, 15, mvsp.currentY, mYY2)
      Call DrawLineVerticalSpecial(mvsp, pCol, FULL_COLUMN_DETAIL_FORMAT, 16, mvsp.currentY, mYY2)
      Call DrawLineVerticalSpecial(mvsp, pCol, FULL_COLUMN_DETAIL_FORMAT, 18, mvsp.currentY, mYY2)
      Call DrawLineVerticalSpecial(mvsp, pCol, FULL_COLUMN_DETAIL_FORMAT, 19, mvsp.currentY, mYY2)
   
      mvsp.TableBorder = tbNone
   Else
   
      sTableHead = "ใบสั่งซื้อ / จ้างเลขที่|ลงวันที่|นามผู้ขาย/ผู้รับจ้าง|หมายเลขพัสดุ|รายการสิ่งของ|จำนวน|หน่วยนับ|จำนวนเงิน" & VSP_NEW_LINE
      Call mvsp.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False, True)
      
      mvsp.FontSize = msizeH
      mvsp.TableBorder = tbdTemp
      mvsp.FontBold = mfntB
   End If
   

   
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Sub PrintTotal_and_VAT()
On Error GoTo ErrHandle
Dim strformat As String
Dim pCol() As Long
Dim amount_tot As Double
Dim nonvat_tot As Double
Dim vat_total As Double
Dim mfntB As Boolean
Dim mtbBorder As TableBorderSettings

   mfntB = mvsp.FontBold
   mtbBorder = mvsp.TableBorder
   mvsp.FontBold = True
   
   If mVAT_TYPE = mstrNON_VAT_RATE Then
      mvat = 0
      amount_tot = SUM_TOTAL(CONST_SUM_TOT_PRICE)
      nonvat_tot = SUM_TOTAL(CONST_SUM_TOT_PRICE)
      vat_total = CDbl("0.00")
   ElseIf mVAT_TYPE = mstrTOT_VAT_RATE Then
      amount_tot = SUM_TOTAL(CONST_SUM_TOT_PRICE)
      nonvat_tot = (100 * amount_tot) / (100 + mvat)
      vat_total = amount_tot - nonvat_tot
   ElseIf mVAT_TYPE = mstrEXCLUDE_VAT_RATE Then
      amount_tot = SUM_TOTAL(CONST_SUM_TOT_PRICE)
      nonvat_tot = SUM_TOTAL(CONST_SUM_TOT_PRICE)
      amount_tot = ((100 + mvat) * amount_tot) / 100
      vat_total = amount_tot - nonvat_tot
   End If
   
   strformat = "<12|^9|<20|<12|>21|>7|<9|>10" & VSP_NEW_LINE
   strprint = "||||" & "ราคา" & "|" & _
               "||" & Format(val(nonvat_tot), "#,##0.00")
   If mChkReportFull Then
      strprint = strprint & "||||||||||||" & VSP_NEW_LINE
      Call mvsp.AddTable(FULL_DETAIL_FORMAT1, "", strprint, pCol(), , , , , , True)
   Else
      strprint = strprint & VSP_NEW_LINE
      Call mvsp.AddTable(strformat, "", strprint, pCol(), , , , , , True)
   End If
   
   strprint = "||||" & "ภาษี " & mvat & " %" & "|" & _
               "||" & Format(vat_total, "#,##0.00")

   If mChkReportFull Then
      strprint = strprint & "||||||||||||" & VSP_NEW_LINE
      Call mvsp.AddTable(FULL_DETAIL_FORMAT1, "", strprint, pCol(), , , , , , True)
   Else
      strprint = strprint & VSP_NEW_LINE
      Call mvsp.AddTable(strformat, "", strprint, pCol(), , , , , , True)
   End If



   strprint = "||||" & "รวมเงิน" & "|" & _
               "||" & Format(amount_tot, "#,##0.00")
               
   If mChkReportFull Then
      strprint = strprint & "||||||||||||" & VSP_NEW_LINE
      Call mvsp.AddTable(FULL_DETAIL_FORMAT1, "", strprint, pCol(), , , , , , True, True)
   Else
      strprint = strprint & VSP_NEW_LINE
      Call mvsp.AddTable(strformat, "", strprint, pCol(), , , , , , True)
   End If
   
   mvsp.FontBold = mfntB
   mvsp.TableBorder = mtbBorder

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal_and_VAT")
   Err.Raise gErrhandler.LastErrNo, "PrintTotal_and_VAT", gErrhandler.LastErrMsg
End Sub



