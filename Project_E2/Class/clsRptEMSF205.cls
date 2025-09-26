VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF205"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSF205"
Private Const SCREEN_ID = "EMSF205"
Private Const TITLE_NAME = "ใบแจ้งเลิกเช่าเครื่องจักรกล"
Private Const C_ORIENTATION = orPortrait
Private Const C_START_DATE = "เริ่มใช้ 1 ตุลาคม 2554"
Private Const C_ED4 = "แบบ ED5"
Private Const C_HEAD_RE_DOH = "ค่าเครื่องจักรกลของกรมทางหลวง"
Private Const BOXCHKYES = "þ"
Private Const BOXCHKNO = "o"

Private Const C_HEAD_FILE_FORMAT As String = "<25|^50|>25;"
Private Const C_HEAD_FILE_FORMAT2 As String = "<70|>30;"
Private Const C_HEAD_FILE_FORMAT3 As String = "<8|<22|^40|>30;"   'for rectangle
Private Const COLUMN_FORMAT  As String = "^5|^16|^16|^12|^12|^13|^16|^12;"
Private Const DETAIL_FORMAT  As String = "^5|<16|^16|^12|^12|^13|<16|^12;"


Private Const CONST_COL_COUNT = 8
Private Const CONST_NO = 0 'ที่
Private Const CONST_DOC_NO = 1 'เลขที่สัญญาเช่า
Private Const CONST_DOH_NO = 2 'หมายเลขเครื่องจักรกล
Private Const CONST_EFF_DATE = 3  'วันที่ต้องการใช้
Private Const CONST_EXP_DATE = 4  'ต้องการเช่าถึง
Private Const CONST_CANCEL_DATE = 5  'วันที่สิ้นสุดการเช่า
Private Const CONST_CANCEL_CAUSE = 6  'สาเหตุการเลิกเช่า
Private Const CONST_FLAG_BEFORE_RENT = 7  'เลิกเช่าก่อนเริ่มสัญญาเช่า

Private sRenterName As String
Private sRenterPos As String
Private sRenterDate As String

Private sLessorName As String
Private sLessorPos As String
Private sLessorDate As String


Private mLineDiff As Double


Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private F205_No As String
Private F205_Date As String
Private F205_Flag_APPR As String
Private F205_Rent_code As String
Private F205_Rent_name As String
Dim flaglastrec As Boolean
Dim strPrint As String
Dim pcol() As Long
'Dim mTmpDataCancelDate() As String
Dim sum_tot() As Double
Dim mYY As Double
Dim mFlag_Chk_Use As Boolean
Private mOverleyY As Double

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
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   If Not Operate(errcode) Then
      Previews = False
   Else
      Previews = True
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function
Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strBudget As String
   Dim strDate As String
   Dim strORg_name As String
   Dim pcol() As Long
   Dim strFormat As String
   Dim LastY As Double
   With mVSP
      
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      If mParam("BUDGET_EQUIP_TYPE") = "F" Then
         strBudget = gBudgetEquipType.NonGov_Desc
      Else
         strBudget = gBudgetEquipType.Gov_Desc
      End If
      
      .TableBorder = tbNone
      
'=========================================================================================
   .FontName = G_FONTNAMETOP
   .FontSize = 10
   LastY = .currentY
   Call .AddTable(C_HEAD_FILE_FORMAT, "", "||" & C_START_DATE, pcol())
      
   .StartTable
            .FontName = G_FONTNAMEPAGEDATE
            .FontSize = 14
            LastY = .currentY
         Call DrawRectangle(mVSP, pcol(), C_HEAD_FILE_FORMAT3, LastY, mVSP.currentY + 400, 1)
         Call .AddTable(C_HEAD_FILE_FORMAT, "", C_ED4 & "|" & "" & "|" & "" & "" & "" & "", pcol())
    .EndTable
       
   .FontName = G_FONTNAMETOP
   .FontSize = 16
   .FontBold = G_FONTBOLDTOP
   LastY = .currentY
   mOverleyY = .currentY
   Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME & "|;", pcol())


   .FontName = G_FONTNAMETOP
   .FontSize = 14
   .FontBold = G_FONTBOLDTOP
   LastY = .currentY
   strPrint = "|" & strBudget & C_HEAD_RE_DOH & "|;"
   Call .AddTable(C_HEAD_FILE_FORMAT, "", strPrint, pcol())
      
   .FontName = G_FONTNAMETOP
   .FontSize = 10
   .currentY = LastY
   strDate = GetServerUserDate(True)
   strPrint = "||วันที่พิมพ์ : " & strDate & ";"
   Call .AddTable(C_HEAD_FILE_FORMAT, "", strPrint, pcol())

    .currentY = .currentY + 324 'line feed
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZEDETAIL
      LastY = .currentY
      Call .AddTable(C_HEAD_FILE_FORMAT2, "", "ศูนย์เครื่องจักรกล " & F205_Rent_code & " " & F205_Rent_name & "|" & "เลขที่ " & mParam("DOC_NO"), pcol())
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZEDETAIL
      LastY = .currentY
           Call .AddTable(C_HEAD_FILE_FORMAT2, "", "โปรดดำเนินการให้เลิกเช่าเครื่องจักรกลตามที่ระบุไว้ข้างล่างนี้|วันที่ " & ThaiShortDate(DateDMY2YMD(F205_Date)), pcol())

'==========================================================================================
       Call PrintHeader
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
   
   End With


      
'=========================================================================================

      
'      .StartTable
'         .FontName = G_FONTNAMETOP
'         .FontSize = 14
'         .FontBold = G_FONTBOLDTOP
'         Call DrawRectangle(mvsp, pcol(), C_HEAD_FILE_FORMAT3, mvsp.currentY, mvsp.currentY + 400, 1)
'         mOverleyY = mvsp.currentY
'         Call .AddTable(C_HEAD_FILE_FORMAT, "", C_ED4 & "|" & TITLE_NAME & "|", pcol())
'         Call .TableCell(True, tcFontBold, 1, 2)
'      .EndTable
'      .StartTable
'         .FontName = G_FONTNAMEPAGEDATE
'         .FontSize = 14
'         strDate = GetServerUserDate(True)
'         Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & strBudget & C_HEAD_RE_DOH & "|วันที่พิมพ์ : " & strDate, pcol())
'         Call .TableCell(True, tcFontBold, 1, 2)
'      .EndTable
'
'      .FontSize = G_FONTSIZEDETAIL
'      Call .AddTable(C_HEAD_FILE_FORMAT2, "", "ศูนย์เครื่องจักรกล " & F205_Rent_code & " " & F205_Rent_name & "|" & "เลขที่ " & mParam("DOC_NO"), pcol())
'      Call .AddTable(C_HEAD_FILE_FORMAT2, "", "โปรดดำเนินการให้เลิกเช่าเครื่องจักรกลตามที่ระบุไว้ข้างล่างนี้|วันที่ " & ThaiShortDate(DateDMY2YMD(F205_Date)), pcol())
'
''==========================================================================================
'       Call PrintHeader
'      .TableBorder = tblBorder
'      .FontSize = intFSize
''      .FontBold = blnFBold
'
'
'   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim pcol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim mYY As Double
   If Not mblnPrintHeader Then Exit Sub
   
   
   mVSP.FontName = G_FONTNAMEPAGEDATE
   mVSP.FontSize = G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbColumns
   mYY = mVSP.currentY
   Call DrawLineHorizonSpecial(mVSP, pcol, COLUMN_FORMAT, 1, CONST_COL_COUNT)
   sTableHead = "ที่|เลขที่สัญญาเช่า|หมายเลข|วันที่ต้องการใช้|ต้องการเช่าถึง|วันที่สิ้นสุดการเช่า|สาเหตุการเลิกเช่า|เลิกเช่าก่อนเริ่ม;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pcol())
   
   sTableHead = "||เครื่องจักรกล|||||สัญญาเช่า;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pcol())
   
   Call DrawLineVerticalSpecial(mVSP, pcol, COLUMN_FORMAT, 1, mVSP.currentY, mYY)
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mYY)
   Call DrawLineHorizonSpecial(mVSP, pcol, COLUMN_FORMAT, 1, CONST_COL_COUNT)
   
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim Rowcount As Long
Dim lngRowCount As Long, lngColCount As Long
Dim pData() As String
Dim pDataReturn() As String
Dim i As Long
Dim strPrint As String
Dim pcol() As Long

   Dim pCancelRentDID As String
   Dim pRentID As String
   Dim pRentDocNo As String
   Dim pDohID As String
   Dim pDohNo As String
   Dim pRentEffDate As String
   Dim pRentExpDate As String
   Dim pRentEndDate As String
   Dim pFlagBeforeRent As String
   Dim pCancelCause As String
   Dim pTransport As String
   Dim pCancelDate As String
   Dim pOrgCode As String
   Dim pOrgSubCode As String
   Dim cls As clsPipeData

   GetData = False
   
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", mParam("DOC_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_GetCancelRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode, , , , "") Then GoTo BEFORE_EXIT

   'Output Data


   sRenterName = SASDGetValue(gSASc, rcode, "SIGN_RENTER_NAME")
   sRenterPos = SASDGetValue(gSASc, rcode, "SIGN_RENTER_POS")
   sRenterDate = ThaiDate(SASDGetValue(gSASc, rcode, "SIGN_RENTER_DATE"))
   
   sLessorName = SASDGetValue(gSASc, rcode, "SIGN_LESSOR_NAME")
   sLessorPos = SASDGetValue(gSASc, rcode, "SIGN_LESSOR_POS")
   sLessorDate = ThaiDate(SASDGetValue(gSASc, rcode, "SIGN_LESSOR_DATE"))
   
   
   F205_Date = UserDateToThai(gSASc.SASDGetValue(rcode, "DOC_DATE"))
   F205_Flag_APPR = gSASc.SASDGetValue(rcode, "FLAG_APPR")
   
   pOrgCode = mParam("ORG_CODE")
   pOrgSubCode = mParam("ORG_SUB_CODE")
   
   F205_Rent_code = pOrgCode & " - " & pOrgSubCode
   F205_Rent_name = mParam("ORG_NAME")

  ' *** Get Data Detail ***
  
   sData = SASDGetValue(gSASc, rcode, "RECORD_COUNT")
   Rowcount = val(sData)

   If Rowcount < 1 Then GoTo BEFORE_EXIT
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, RowPipe, Rowcount, 12, rcode) Then GoTo BEFORE_EXIT

   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   Set mArray = New CgrdArray
   mArray.init (CONST_COL_COUNT)
   mArray.Clear

   For i = 1 To Rowcount
   
      Call cls.SetValue(i - 1, "RECORD")
     
      pCancelRentDID = cls.GetValue(i - 1)
      pRentID = cls.GetValue(i - 1)
      pDohID = cls.GetValue(i - 1)
      pDohNo = cls.GetValue(i - 1)
      pRentDocNo = cls.GetValue(i - 1)
      pRentEffDate = cls.GetValue(i - 1)
      pRentExpDate = cls.GetValue(i - 1)
      pRentEndDate = cls.GetValue(i - 1)
      pFlagBeforeRent = cls.GetValue(i - 1)
      pCancelCause = cls.GetValue(i - 1)
      pTransport = cls.GetValue(i - 1)
      pCancelDate = cls.GetValue(i - 1)
      
      If pFlagBeforeRent = ACTIVE_CODE Then
         pCancelDate = "-"
         pFlagBeforeRent = "/"
      Else
         pCancelDate = ThaiDate(pCancelDate)
         pFlagBeforeRent = ""
      End If
      
      pData(CONST_NO) = CStr(i)
      pData(CONST_DOC_NO) = pRentDocNo
      pData(CONST_DOH_NO) = Format_Machine(pDohNo)
      pData(CONST_EFF_DATE) = ThaiDate(pRentEffDate)
      pData(CONST_EXP_DATE) = ThaiDate(pRentExpDate)
      pData(CONST_CANCEL_DATE) = pCancelDate
      pData(CONST_CANCEL_CAUSE) = pCancelCause
      
      pData(CONST_FLAG_BEFORE_RENT) = pFlagBeforeRent

      mArray.Add pData
      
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


Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long

   Operate = False
      With mVSP
      
'CODE_OLD
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 500 'G_MARGINLEFT
      .MarginRight = 500 'G_MARGINRIGHT
      .Orientation = C_ORIENTATION

      If Not GetData(errcode) Then Exit Function
      
'/////////////////////////////////StartDoc//////////////////////////////////////
'      .Orientation = C_ORIENTATION
'      .MarginTop = G_SRH_MARGINTOP
'      .MarginBottom = G_SRH_MARGINBOTTOM
'      .MarginLeft = G_SRH_MARGINLEFT
'      .MarginRight = G_SRH_MARGINRIGHT
      .TableBorder = tbAll
      flaglastrec = False
      .StartDoc

      .FontName = G_SRH_FONTNAMEDETAIL
      .FontSize = G_SRH_FONTSIZEDETAIL
      .FontBold = G_SRH_FONTBOLDDETAIL


'      .StartDoc (True)
'
'      .FontName = G_FONTNAMEDETAIL
'      .FontSize = G_FONTSIZEDETAIL
'      .FontBold = G_FONTBOLDDETAIL
'      .TableBorder = tbAll
'      flaglastrec = False
      
      
         For i = 1 To mArray.ItemCount
         
'            strprint = i & "|"
'            If mArray(i, CONST_DOH_NO) <> "" Then
'               strprint = strprint & Format_Machine(mArray(i, CONST_DOH_NO)) & "|"
'            Else
'               strprint = strprint & mArray(i, CONST_EQ_TYPE_CODE) & "|"
'            End If
'               strprint = strprint & mArray(i, CONST_CON_EFF_DATE) & "|"
'               strprint = strprint & mArray(i, CONST_CON_END_DATE) & "|"
'               strprint = strprint & mArray(i, CONST_TIME_RENT) & "|"
'               strprint = strprint & mArray(i, CONST_RENT_TYPE_NAME) & "|"
'               strprint = strprint & Format(mArray(i, CONST_RATE_RENT), "#,##0.00") & "|"
'               strprint = strprint & Format(mArray(i, CONST_SUM_RENT), "#,##0.00") & "|"
'               strprint = strprint & mArray(i, CONST_WORK_TYPE_CODE) & "|"
'            If mArray(i, CONST_STATUS) = "Y" Then
'               strprint = strprint & "/" & "|;"
'            Else
'               strprint = strprint & "|;"
'            End If
            
            '10/09/2553
            'If mArray(i, CONST_STATUS) = "Y" Then
               strPrint = i & "|"
               strPrint = strPrint & mArray(i, CONST_DOC_NO) & "|"
               strPrint = strPrint & mArray(i, CONST_DOH_NO) & "|"
               strPrint = strPrint & mArray(i, CONST_EFF_DATE) & "|"
               strPrint = strPrint & mArray(i, CONST_EXP_DATE) & "|"
               strPrint = strPrint & mArray(i, CONST_CANCEL_DATE) & "|"
               strPrint = strPrint & mArray(i, CONST_CANCEL_CAUSE) & "|"
               strPrint = strPrint & mArray(i, CONST_FLAG_BEFORE_RENT) & "|;"
   '            If mArray(i, CONST_STATUS) = "Y" Then
   '               strprint = strprint & "/" & "|;"
   '            Else
   '               strprint = strprint & "|;"
   '            End If
               Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pcol, "0|0|0|0|0|0|0.9|0")
               'sum_tot(CONST_SUM_RENT) = sum_tot(CONST_SUM_RENT) + Format(val(mArray(i, CONST_SUM_RENT)), "###0.00")
            'End If
         Next i
         flaglastrec = True
         mYY = .currentY
         .TableBorder = tbNone
         Call Print_FootPage
         .EndDoc
         Call modUtil.PrintOverlayPageNoForm(mVSP, , mOverleyY)
         End With
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub Print_FootPage()
On Error GoTo ErrHandle
Dim strAPPR As String
Dim strFormat As String

   mVSP.FontName = G_SRH_FONTNAMEDETAIL
   mVSP.FontSize = G_SRH_FONTSIZEDETAIL
   mVSP.FontBold = G_SRH_FONTBOLDDETAIL
   mVSP.FreeLine
   '/*check height page*/
   If mVSP.PageHeight - (mVSP.currentY + mVSP.MarginBottom) < 3667.2 Then mVSP.NewPage
   strFormat = "<5|<30|^55|^35;"
   'Call mVSP.AddTable(strformat, "", "|ตรวจสอบแล้ว||การอนุมัติให้เช่าใช้เครื่องจักรกล;", pcol())
   strFormat = "<5|^5|<25|^55|^10|^5|<20;"

'Do Line Space
      mVSP.StartTable
         Call mVSP.AddTable(strFormat, "", "|" & "" & "|" & "" & "|||" & "" & "|" & "" & ";", pcol(), , , , , , True)
         Call mVSP.TableCell("Wingdings", tcFontName, 1, 2)
         Call mVSP.TableCell("Wingdings", tcFontName, 1, 6)
      mVSP.EndTable
      mVSP.StartTable
         Call mVSP.AddTable(strFormat, "", "|" & "" & "|" & "" & "|||" & "" & "|" & "" & ";", pcol(), , , , , , True)
         Call mVSP.TableCell("Wingdings", tcFontName, 1, 2)
         Call mVSP.TableCell("Wingdings", tcFontName, 1, 6)
      mVSP.EndTable


   
   'เว้นว่าง
   mVSP.FreeLine
   strFormat = "<13|>8|^25|<7|>8|^25|<12;"
   strPrint = "|(ลงชื่อ)||ผู้เช่า|(ลงชื่อ)||ผู้ให้เช่า;"
   Call mVSP.AddTable(strFormat, "", strPrint, pcol, , , , , , True)
   Call DrawDotUnderLine(mVSP, strFormat, 3)
   Call DrawDotUnderLine(mVSP, strFormat, 6)
   
   strPrint = "|(|" & sRenterName & "|)|(|" & sLessorName & "|);"
   Call mVSP.AddTable(strFormat, "", strPrint, pcol, , , , , , True)
   Call DrawDotUnderLine(mVSP, strFormat, 3)
   Call DrawDotUnderLine(mVSP, strFormat, 6)
   
   strPrint = "|ตำแหน่ง|" & sRenterPos & "||ตำแหน่ง|" & sLessorPos & "|;"
   Call mVSP.AddTable(strFormat, "", strPrint, pcol, , , , , , True)
   Call DrawDotUnderLine(mVSP, strFormat, 3)
   Call DrawDotUnderLine(mVSP, strFormat, 6)
   
   
   strFormat = "<15|>5|^5|^5|^11|^5|^5|<4|>5|^5|^5|^11|^5|^5|<7;"
   strPrint = "|วันที่|" & Mid(sRenterDate, 1, 2) & "|เดือน|" & LongMonthTH(val(Mid(sRenterDate, 4, 2))) & "|พ.ศ.|" & Mid(sRenterDate, 7)
   strPrint = strPrint & "||วันที่|" & Mid(sLessorDate, 1, 2) & "|เดือน|" & LongMonthTH(val(Mid(sLessorDate, 4, 2))) & "|พ.ศ.|" & Mid(sLessorDate, 7) & "|;"
   Call mVSP.AddTable(strFormat, "", strPrint, pcol, , , , , , True)
   Call DrawDotUnderLine(mVSP, strFormat, 3)
   Call DrawDotUnderLine(mVSP, strFormat, 5)
   Call DrawDotUnderLine(mVSP, strFormat, 7)
   Call DrawDotUnderLine(mVSP, strFormat, 10)
   Call DrawDotUnderLine(mVSP, strFormat, 12)
   Call DrawDotUnderLine(mVSP, strFormat, 14)
   
   
   mVSP.FontSize = 9
    strFormat = "<26|<37|<35;"
   Call mVSP.AddTable(strFormat, "", "ต้นฉบับ - ผู้ให้เช่า||;", pcol, , , , , , True)
   Call mVSP.AddTable(strFormat, "", "สัญญาคู่ฉบับ - ผู้เช่า||;", pcol, , , , , , True)



'=======================================================================

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_FootPage")
   Err.Raise gErrhandler.LastErrNo, "Print_FootPage", gErrhandler.LastErrMsg
End Sub

Private Function CheckBoxYesNO(pData As String) As String
On Error GoTo ErrHandle
   If pData = "Y" Then
      CheckBoxYesNO = BOXCHKYES
   Else
      CheckBoxYesNO = BOXCHKNO
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckBoxYesNO")
   Err.Raise gErrhandler.LastErrNo, "CheckBoxYesNO", gErrhandler.LastErrMsg
End Function
