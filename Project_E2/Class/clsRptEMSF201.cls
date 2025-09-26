VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF201"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSF201"
Private Const SCREEN_ID = "EMSF201"
Private Const TITLE_NAME = "สัญญาเช่าเครื่องจักรกล"
Private Const C_ORIENTATION = orPortrait
Private Const C_START_DATE = "เริ่มใช้ 1 ตุลาคม 2554"
Private Const C_ED4 = "แบบ ED4"
Private Const C_HEAD_RE_DOH = "งานเงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง"
Private Const BOXCHKYES = "þ"
Private Const BOXCHKNO = "o"

Private Const C_HEAD_FILE_FORMAT As String = "<30|^45|>25;"
Private Const C_HEAD_FILE_FORMAT2 As String = "<70|>30;"
Private Const C_HEAD_FILE_FORMAT3 As String = "<8|<22|^40|>30;"   'for rectangle
'Private Const COLUMN_FORMAT  As String = "^4|^16|^11|^11|^12|^10|^12|^13|^12|^5;"
'Private Const DETAIL_FORMAT  As String = "^4|^16|^11|^11|<12|^10|>12|>13|>12|^5;"
'Private Const DETAIL2_FORMAT  As String = "^5|^16|^12|^12|^9|>35|>12|>5;"
'Private Const FOOTER_FORMAT  As String = "^34|^11|^14|>10|^11|^14|>10;"
Private COLUMN_FORMAT   As String
Private DETAIL_FORMAT   As String
Private DETAIL2_FORMAT   As String
Private FOOTER_FORMAT   As String

Private Const CONST_COL_COUNT = 13
Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1 'รหัสหมายเลขเครื่องจักร
Private Const CONST_CON_EFF_DATE = 2  'วันที่เริ่มสัญญาเช่า
Private Const CONST_CON_END_DATE = 3  'วันที่สิ้นสุดการเช่าจริง
Private Const CONST_TIME_RENT = 4  'ระยะเวลาในการเช่า
Private Const CONST_RENT_TYPE_NAME = 5  'ประเภท
Private Const CONST_RENT_AMT = 6 'อัตราค่าเช่า (บาท)
Private Const CONST_OT_RATE = 7 'อัตราค่าเช่าเกินเวลา (บาท)
Private Const CONST_DEIVE_AMT = 8 'อัตราพนักงานขับ / ควบคุม (บาท)
Private Const CONST_SUM_RENT = 9 'รวมราคาค่าเช่า
Private Const CONST_WORK_TYPE_CODE = 10  'รหัสรายละเอียดงาน
Private Const CONST_STATUS = 11  'สถานะ Y = ให้เช่าN = ไม่ให้เช่า
Private Const CONST_MONTHS = 12
Private Const CONST_WEEKS = 13
Private Const CONST_DAYS = 14
Private Const CONST_HOURS = 15
Private Const CONST_EQ_TYPE_CODE = 12


Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private F201_Gather_Flag As String
Private F201_Doc_No As String
Private F201_Date As String
Private F201_Flag_APPR As String
Private F201_Rent_Code As String
Private F201_Rent_Name As String
Private F201_Discount_Amt As String
Private F201_Discount_Percent As String
Private F201_Net_Rent_Amt As Double
Private F201_Vat_Percent As String
Private F201_Vat_Amt As String
Private totAmt As Double
Private F201_Bail_Percent As String
Private F201_Bail_Amt As String
Private F201_Rent_Money_name As String
Private F201_Instal_Type As String
Private F201_Sign_Renter_Name As String
Private F201_Sign_Renter_Pos As String
Private F201_Sign_Renter_Date As String
Private F201_Sign_Lessor_Name As String
Private F201_Sign_Lessor_Pos As String
Private F201_Sign_Lessor_Date As String

Private Discount_Amt As Double
Private Bail_Amt As Double
Private Vat_Amt As Double

Private mLineDiff As Double
Dim flaglastrec As Boolean
Dim strPrint As String
Dim pcol() As Long
Dim sum_tot() As Double
Dim mYY As Double
Dim mFlag_Chk_Use As Boolean
Private mOverleyY As Double

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    
    mLineDiff = 324
    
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

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
'Set mcgrdArray = RHS

End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property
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
   strPrint = "|" & C_HEAD_RE_DOH & "|;"
   Call .AddTable(C_HEAD_FILE_FORMAT, "", strPrint, pcol())
      
   .FontName = G_FONTNAMETOP
   .FontSize = 10
   .currentY = LastY
   strDate = GetServerUserDate(True)
   strPrint = "||วันที่พิมพ์ : " & strDate & ";"
   Call .AddTable(C_HEAD_FILE_FORMAT, "", strPrint, pcol())

    .currentY = .currentY + mLineDiff 'line feed
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZEDETAIL
      LastY = .currentY
      If F201_Gather_Flag = "Y" Then
            Call .AddTable(C_HEAD_FILE_FORMAT2, "", "ศูนย์เครื่องจักรกล " & F201_Rent_Code & " " & F201_Rent_Name & "|" & "เลขที่ " & mParam("DOC_NO") & "(เหมาหมวดรายปี)", pcol())
      Else
            Call .AddTable(C_HEAD_FILE_FORMAT2, "", "ศูนย์เครื่องจักรกล " & F201_Rent_Code & " " & F201_Rent_Name & "|" & "เลขที่ " & mParam("DOC_NO"), pcol())
      End If
      Call .AddTable(C_HEAD_FILE_FORMAT2, "", "ผู้เช่าตกลงเช่าเครื่องจักรกลจากผู้ให้เช่าตามที่ระบุไว้ข้างล่างนี้|วันที่ " & ThaiShortDate(DateDMY2YMD(F201_Date)), pcol())
      
'==========================================================================================
       Call PrintHeader
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

   
   End With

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
   Call DrawLineHorizonSpecial(mVSP, pcol, COLUMN_FORMAT, 1, 11)
   sTableHead = "ที่|หมายเลข" & vbCrLf & "เครื่องจักรกล|วันที่ต้องการใช้|ต้องการเช่าถึง|ระยะเวลาที่" & vbCrLf & "เช่า|ประเภท|อัตราค่าเช่า (บาท)|อัตราค่าเช่าเกินเวลา (บาท/ช.ม.)|อัตราพนักงานขับ/ควบคุม (บาท)|รวมค่าเช่า (บาท)|รหัสงาน;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pcol())
   
   Call DrawLineVerticalSpecial(mVSP, pcol, COLUMN_FORMAT, 1, mVSP.currentY, mYY)
   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mYY)
   Call DrawLineHorizonSpecial(mVSP, pcol, COLUMN_FORMAT, 1, 11)
   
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
Dim lngRowCount As Long
Dim lngColCount As Long
Dim pData() As String, pDataReturn() As String
Dim i As Long
Dim strPrint As String
Dim pcol() As Long
Dim dConEffDate As Date
Dim dConEndDate As Date
Dim rentTypeCode As String
Dim rentTime As Double
Dim tmp As String
Dim months As Long: Dim weeks As Long: Dim days As Long: Dim hours As Long
   GetData = False
   
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", mParam("DOC_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", mParam("ORG_CENTER")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE", mParam("RENT_TYPE")) Then GoTo BEFORE_EXIT
      
   If Not CallService(gSASc, "E2_GetEquipRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, rcode, , , , "") Then GoTo BEFORE_EXIT
   
'Output Data
   F201_Date = UserDateToThai(gSASc.SASDGetValue(rcode, "DOC_DATE"))
   F201_Flag_APPR = gSASc.SASDGetValue(rcode, "FLAG_APPR")
   F201_Gather_Flag = gSASc.SASDGetValue(rcode, "GATHER_FLAG")
   F201_Rent_Code = Format_Org(gSASc.SASDGetValue(rcode, "RENT_ORG_CODE"))
   F201_Rent_Name = gSASc.SASDGetValue(rcode, "RENT_ORG_NAME")
   F201_Discount_Amt = gSASc.SASDGetValue(rcode, "DISCOUNT_AMT")
   F201_Discount_Percent = gSASc.SASDGetValue(rcode, "DISCOUNT_PERCENT")
   F201_Vat_Percent = gSASc.SASDGetValue(rcode, "VAT_PERCENT")
   F201_Vat_Amt = gSASc.SASDGetValue(rcode, "VAT_AMT")
   F201_Bail_Percent = gSASc.SASDGetValue(rcode, "BAIL_PERCENT")
   F201_Bail_Amt = gSASc.SASDGetValue(rcode, "BAIL_AMT")
   F201_Rent_Money_name = gSASc.SASDGetValue(rcode, "RENT_MONEY_NAME")
   F201_Instal_Type = gSASc.SASDGetValue(rcode, "INSTAL_TYPE")
   F201_Sign_Renter_Name = gSASc.SASDGetValue(rcode, "SIGN_RENTER_NAME")
   F201_Sign_Renter_Pos = gSASc.SASDGetValue(rcode, "SIGN_RENTER_POS")
   F201_Sign_Renter_Date = UserDateToThai(gSASc.SASDGetValue(rcode, "SIGN_RENTER_DATE"))
   F201_Sign_Lessor_Name = gSASc.SASDGetValue(rcode, "SIGN_LESSOR_NAME")
   F201_Sign_Lessor_Pos = gSASc.SASDGetValue(rcode, "SIGN_LESSOR_POS")
   F201_Sign_Lessor_Date = UserDateToThai(gSASc.SASDGetValue(rcode, "SIGN_LESSOR_DATE"))
      
   lngRowCount = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   lngColCount = SASDGetValue(gSASc, rcode, "COL_COUNT")

   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)

   Set mArray = New CgrdArray
   mArray.init (CONST_COL_COUNT)
   mArray.Clear
   
   For i = 0 To Rowcount - 1
         tmp = ""
         months = 0
         weeks = 0
         days = 0
         hours = 0
         Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
         pData(CONST_NO) = i + 1
         pData(CONST_DOH_NO) = pDataReturn(1)
         pData(CONST_CON_EFF_DATE) = ThaiDate(pDataReturn(2))
         pData(CONST_CON_END_DATE) = ThaiDate(pDataReturn(3))
         rentTime = val(pDataReturn(4))
         pData(CONST_RENT_TYPE_NAME) = pDataReturn(13)
         rentTypeCode = pDataReturn(12)
         pData(CONST_RENT_AMT) = pDataReturn(5)
         pData(CONST_OT_RATE) = pDataReturn(33)
         pData(CONST_DEIVE_AMT) = pDataReturn(25)
         pData(CONST_SUM_RENT) = pDataReturn(6)
         pData(CONST_WORK_TYPE_CODE) = pDataReturn(7)
                       
         If rentTypeCode = "H" Then
            hours = val(rentTime)
            rentTime = hours
         Else
            If Len(pData(CONST_CON_EFF_DATE)) > 0 And Len(pData(CONST_CON_END_DATE)) > 0 Then
               dConEffDate = Str2Date(pData(CONST_CON_EFF_DATE))
               dConEndDate = Str2Date(pData(CONST_CON_END_DATE))
               Select Case rentTypeCode
                  Case "M", "A"
                     'rentTime = GetMonthsInBetween(dConEffDate, dConEndDate + 1, months, days)
                     rentTime = GetMonthsInBetweenFromCalRent(modDate.DateToYMD(dConEffDate), modDate.DateToYMD(dConEndDate), months, days)
                  Case "W"
                     rentTime = GetWeeksInBetween(dConEffDate, dConEndDate + 1, weeks, days)
                  Case "D"
                     days = GetDaysInBetween(dConEffDate, dConEndDate + 1)
                     rentTime = days
               End Select
            End If
         End If
         tmp = ""
         If rentTypeCode <> "H" Then
            If months > 0 Then tmp = tmp & months & " เดือน "
            If weeks > 0 Then tmp = tmp & weeks & " สัปดาห์ "
            If days > 0 Then tmp = tmp & days & " วัน "
         Else
            If hours > 0 Then tmp = tmp & hours & " ชั่วโมง "
         End If
         pData(CONST_TIME_RENT) = tmp
         mArray.Add pData()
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
Dim strPrint As String

'COLUMN_FORMAT = "^4|^16|^11|^11|^12|^10|^12|^13|^12|^5;"
'DETAIL_FORMAT = "^4|^16|^11|^11|<12|^10|>12|>13|>12|^5;"
'DETAIL2_FORMAT = "^5|^16|^12|^12|^9|>35|>12|>5;"
'FOOTER_FORMAT = "^34|^11|^14|>10|^11|^14|>10;"
COLUMN_FORMAT = "^5|^12|^12|^12|^12|^9|^10|^13|^15|^13|^5;"
DETAIL_FORMAT = "^5|^12|^12|^12|<12|^9|>10|>13|>15|>13|^5;"
DETAIL2_FORMAT = "^5|^12|^12|^12|^12|>47|>13|>5;"
FOOTER_FORMAT = "^34|^11|^14|>10|^11|^14|>10;"

   Operate = False
      With mVSP

      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM - 250
      .MarginLeft = 500 'G_MARGINLEFT
      .MarginRight = 500 'G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      ReDim sum_tot(CONST_SUM_RENT) As Double
      If Not GetData(errcode) Then Exit Function
      
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      flaglastrec = False
         For i = 1 To mArray.ItemCount
               strPrint = i & "|"
               If mArray(i, CONST_DOH_NO) <> "" Then
                  strPrint = strPrint & Format_Machine(mArray(i, CONST_DOH_NO)) & "|"
               Else
                  strPrint = strPrint & mArray(i, CONST_EQ_TYPE_CODE) & "|"
               End If
               strPrint = strPrint & mArray(i, CONST_CON_EFF_DATE) & "|"
               strPrint = strPrint & mArray(i, CONST_CON_END_DATE) & "|"
               strPrint = strPrint & mArray(i, CONST_TIME_RENT) & "|"
               strPrint = strPrint & mArray(i, CONST_RENT_TYPE_NAME) & "|"
               strPrint = strPrint & Format(mArray(i, CONST_RENT_AMT), "#,##0.00") & "|"
               strPrint = strPrint & Format(mArray(i, CONST_OT_RATE), "#,##0.00") & "|"
               strPrint = strPrint & Format(mArray(i, CONST_DEIVE_AMT), "#,##0.00") & "|"
               strPrint = strPrint & Format(mArray(i, CONST_SUM_RENT), "#,##0.00") & "|"
               strPrint = strPrint & mArray(i, CONST_WORK_TYPE_CODE) & "|;"

               If .currentY > 15500 Then
                  .NewPage
               End If

               Call .AddTable(DETAIL_FORMAT, "", strPrint, pcol, , , , , , True)
               sum_tot(CONST_SUM_RENT) = sum_tot(CONST_SUM_RENT) + Format(val(mArray(i, CONST_SUM_RENT)), "###0.00")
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
   Dim mRENTER_NAME As String
   Dim lessor_name As String
   Dim renter_pos As String
   Dim lessor_pos As String
   Dim tmpY As Double
   Dim sOTDate As String
   
   strPrint = "||||||||รวม|" & Format_Number(sum_tot(CONST_SUM_RENT), 2) & "|;"
   tmpY = mVSP.currentY
   Call mVSP.AddTable(DETAIL_FORMAT, "", strPrint, pcol, , , , , , True)
'   Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 8, 9)
'   Call DrawLineVerticalSpecial(mvsp, pcol(), DETAIL_FORMAT, 8, tmpY, mvsp.currentY)
'   Call DrawLineVerticalSpecial(mvsp, pcol(), DETAIL_FORMAT, 9, tmpY, mvsp.currentY)
'   Call DrawLineVerticalSpecial(mvsp, pcol(), DETAIL_FORMAT, 10, tmpY, mvsp.currentY)
   Call DrawLineHorizonSpecial(mVSP, pcol(), DETAIL_FORMAT, 9, 10)
   Call DrawLineVerticalSpecial(mVSP, pcol(), DETAIL_FORMAT, 9, tmpY, mVSP.currentY)
   Call DrawLineVerticalSpecial(mVSP, pcol(), DETAIL_FORMAT, 10, tmpY, mVSP.currentY)
   Call DrawLineVerticalSpecial(mVSP, pcol(), DETAIL_FORMAT, 11, tmpY, mVSP.currentY)

   F201_Net_Rent_Amt = sum_tot(CONST_SUM_RENT) - val(Format_Number(F201_Discount_Amt, 2, False))
   totAmt = F201_Net_Rent_Amt + val(Format_Number(F201_Vat_Amt, 2, False))
   
   mVSP.FreeLine
   strPrint = "|||||ส่วนลด " & F201_Discount_Percent & "%" & "เป็นจำนวนเงิน|" & Format_Number(F201_Discount_Amt, 2) & "|บาท;"
   If UnFormat_Number(F201_Discount_Amt) > 0 Then Call mVSP.AddTable(DETAIL2_FORMAT, "", strPrint, pcol, , , , , , True)
   
   strPrint = "|||||รวมทั้งหมด |" & Format_Number(F201_Net_Rent_Amt, 2) & "|บาท;"
   Call mVSP.AddTable(DETAIL2_FORMAT, "", strPrint, pcol, , , , , , True)
   
   
   strPrint = "|||||รวม VAT " & F201_Vat_Percent & "% เป็นเงินสุทธิ|" & Format_Number(totAmt, 2) & "|บาท;"
   If val(F201_Vat_Percent) > 0 Then Call mVSP.AddTable(DETAIL2_FORMAT, "", strPrint, pcol, , , , , , True)
   
   strPrint = "|||||ค่าประกันสัญญา " & F201_Bail_Percent & "%" & " เป็นเงินจำนวน|" & Format_Number(F201_Bail_Amt, 2) & "|บาท;"
   If UnFormat_Number(F201_Bail_Amt) > 0 Then Call mVSP.AddTable(DETAIL2_FORMAT, "", strPrint, pcol, , , , , , True)

   strFormat = "<12|<75;"
   Call mVSP.AddTable(strFormat, "", "ประเภทเงินค่าเช่า : " & "|" & F201_Rent_Money_name & ";", pcol())
   
   If F201_Instal_Type = "1" Then
      Call mVSP.AddTable(strFormat, "", "งวดการเก็บค่าเช่า : " & "|" & "เก็บครั้งเดียวเมื่อครบสัญญา" & ";", pcol())
   ElseIf F201_Instal_Type = "2" Then
      Call mVSP.AddTable(strFormat, "", "งวดการเก็บค่าเช่า : " & "|" & "เก็บราย 15 วัน " & ";", pcol())
   Else
      Call mVSP.AddTable(strFormat, "", "งวดการเก็บค่าเช่า : " & "|" & "เก็บรายเดือน" & ";", pcol())
   End If
      
   '/* check height page*/
   mVSP.FreeLine
   If mVSP.PageHeight - (mVSP.currentY + mVSP.MarginBottom) < 1941.6 Then mVSP.NewPage
   strFormat = "100|;"
   mVSP.FontBold = True
   Call mVSP.AddTable(strFormat, "", "หลักเกณฑ์การเช่า" & "|;", pcol())
   strFormat = "<5|<95;"
   mVSP.FontBold = False
   
   If gRentOTImplementFlag <> "Y" Then
      sOTDate = "..................."
   Else
      sOTDate = ThaiShortDate(gRentOTImplementDate)
   End If
   
   Call mVSP.AddTable(strFormat, "", "|1. เครื่องจักรรายเดือน/รายสัปดาห์ เศษของเดือน/สัปดาห์ คิดเฉลี่ยเป็นวัน" & ";", pcol())
   Call mVSP.AddTable(strFormat, "", "|2. เครื่องจักรรายวันคิดค่าเช่าเป็นวันและต้องเช่าไม่น้อยกว่า 1 วัน" & ";", pcol())
   Call mVSP.AddTable(strFormat, "", "|3. เครื่องจักรรายชั่วโมงคิดค่าเช่าเป็นชั่วโมงและต้องเช่าไม่น้อยกว่าชั่วโมงทำงานมาตรฐานต่อวันของเครื่องจักรแต่ละชนิด" & ";", pcol())
   Call mVSP.AddTable(strFormat, "", "|4. ผู้เช่าต้องรับภาระค่าใช้จ่ายในการขนส่งเครื่องจักรกลเฉพาะค่าน้ำมันเชื้อเพลิงและเบี้ยเลี้ยงพนักงานขับรถเอง" & ";", pcol())
   Call mVSP.AddTable(strFormat, "", "|5. เครื่องจักรกลรายวัน, รายชั่วโมง จะคิดค่าเช่าจากรายงานการปฏิบัติงาน หากไม่มีชั่วโมงการปฏิบัติงาน และมีชั่วโมงซ่อม (R), อุปสรรคธรรมชาติ (F)," & ";", pcol())
   Call mVSP.AddTable(strFormat, "", "|   ความผิดผู้ให้เช่า (U) จะไม่คิดค่าเช่าในวันนั้น" & ";", pcol())
   Call mVSP.AddTable(strFormat, "", "|6. เครื่องจักรบางรหัสหากมีการปฏิบัติงานเกิน 7 ชั่วโมง/วัน จะคิดค่าเช่าเพิ่ม ตามชั่วโมงที่เกินคูณกับอัตรารายชั่วโมง" & ";", pcol())
   Call mVSP.AddTable(strFormat, "", "|   (สำหรับสัญญาเช่าที่ทำตั้งแต่วันที่ " & sOTDate & " เป็นต้นไป)" & ";", pcol())
   
   'If mParam("OT_FLAG") = "Y" Then
   '   Call mvsp.AddTable(strFormat, "", "|6. หากมีการปฏิบัติงานเกิน 7 ชั่วโมง/วัน จะคิดค่าเช่าเพิ่ม ตามประเภทการเช่าเฉลี่ยเป็นชั่วโมง (7 ชั่วโมง/วัน)" & ";", pcol())
   'End If
  
   If mVSP.PageHeight - (mVSP.currentY + mVSP.MarginBottom) < 2000 Then mVSP.NewPage
   strFormat = "<5|^5|<25|^55|^10|^5|<20;"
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
   strFormat = "^26|<7|^20|<8|<7|^20|<8;"
   strPrint = "|(ลงชื่อ)" & "||" & "ผู้เช่า|(ลงชื่อ)" & "||" & "ผู้ให้เช่า;"
   Call mVSP.AddTable(strFormat, "", strPrint, pcol, , , , , , True)
   mVSP.penStyle = psDot
   tmpY = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 90
   Call DrawLineHorizonSpecial(mVSP, pcol(), strFormat, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pcol(), strFormat, 6, 6)
   mVSP.currentY = tmpY
   mVSP.penStyle = psDot
   
   strFormat = "^26|>5|^25|<5|>5|^25|<5;"
   strPrint = "|(|" & F201_Sign_Renter_Name & "|" & ")|(|" & F201_Sign_Lessor_Name & "|" & ");"
   Call mVSP.AddTable(strFormat, "", strPrint, pcol, , , , , , True)
   mVSP.penStyle = psDot
   tmpY = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 90
   Call DrawLineHorizonSpecial(mVSP, pcol(), strFormat, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pcol(), strFormat, 6, 6)
   mVSP.currentY = tmpY
   mVSP.penStyle = psDot
   
   strFormat = "^25|<7|^24|<4|<7|^24|<5;"
   strPrint = "|ตำแหน่ง|" & F201_Sign_Renter_Pos & "|" & "|ตำแหน่ง|" & F201_Sign_Lessor_Pos & "|" & ";"
   Call mVSP.AddTable(strFormat, "", strPrint, pcol, , , , , , True)
   mVSP.penStyle = psDot
   tmpY = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 90
   Call DrawLineHorizonSpecial(mVSP, pcol(), strFormat, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pcol(), strFormat, 6, 6)
   mVSP.currentY = tmpY
   mVSP.penStyle = psDot

   strFormat = "^25|<4|^4|^5|^8|^4|^5|^2|<4|^4|^5|^8|^4|^6;"
    If ((Len(F201_Sign_Renter_Date) > 0) And (Len(F201_Sign_Lessor_Date) > 0)) Then
         strPrint = "|วันที่|" & val(Mid(F201_Sign_Renter_Date, 1, 2)) & "|เดือน|" & Space$(2) & ShortMonthTH(val(Mid(F201_Sign_Renter_Date, 4, 5))) & "|พ.ศ.|" & Space$(2) & Right$(F201_Sign_Renter_Date, 4) & "||วันที่|" & val(Mid(F201_Sign_Lessor_Date, 1, 2)) & "|เดือน|" & Space$(2) & ShortMonthTH(val(Mid(F201_Sign_Lessor_Date, 4, 5))) & "|พ.ศ.|" & Space$(2) & Right$(F201_Sign_Lessor_Date, 4) & ";"
   ElseIf ((Len(F201_Sign_Renter_Date) > 0) And (Len(F201_Sign_Lessor_Date) <= 0)) Then
         strPrint = "|วันที่|" & val(Mid(F201_Sign_Renter_Date, 1, 2)) & "|เดือน|" & Space$(2) & ShortMonthTH(val(Mid(F201_Sign_Renter_Date, 4, 5))) & "|พ.ศ.|" & Space$(2) & Right$(F201_Sign_Renter_Date, 4) & "|||||||;"
   ElseIf ((Len(F201_Sign_Renter_Date) <= 0) And (Len(F201_Sign_Lessor_Date) > 0)) Then
         strPrint = "||||||||วันที่|" & val(Mid(F201_Sign_Lessor_Date, 1, 2)) & "|เดือน|" & Space$(2) & ShortMonthTH(val(Mid(F201_Sign_Lessor_Date, 4, 5))) & "|พ.ศ.|" & Space$(2) & Right$(F201_Sign_Lessor_Date, 4) & ";"
   Else
      strPrint = "|วันที่||เดือน||พ.ศ.|||วันที่||เดือน||พ.ศ.|;"
   End If
   Call mVSP.AddTable(strFormat, "", strPrint, pcol, , , , , , True)
   mVSP.penStyle = psDot
   tmpY = mVSP.currentY
   mVSP.currentY = mVSP.currentY - 90
   Call DrawLineHorizonSpecial(mVSP, pcol(), strFormat, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pcol(), strFormat, 5, 5)
   Call DrawLineHorizonSpecial(mVSP, pcol(), strFormat, 7, 7)
   Call DrawLineHorizonSpecial(mVSP, pcol(), strFormat, 10, 10)
   Call DrawLineHorizonSpecial(mVSP, pcol(), strFormat, 12, 12)
   Call DrawLineHorizonSpecial(mVSP, pcol(), strFormat, 14, 14)

   strFormat = "<26|<37|<35;"
   mVSP.FontSize = 9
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
