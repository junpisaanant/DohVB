VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR314"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptACCR314"
Private Const SCREEN_ID = "ACCR314"
Private Const TITLE_NAME = "งานเงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมการทางหลวง"
Private Const TITLE_NAME2 = "รายงานเงินคงเหลือประจำวัน"
Private Const C_ORIENTATION = orPortrait

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT   As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT   As String '= "^4|^7|^8|^8|^12|^8|<8|<10|<8|<8|<10|>9;"

Private mCArray As CgrdArray
Private mCArrayChq As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private mTmpLine As Double

Dim rcode As Long
Dim pData() As String
Dim strprint As String
Dim pDataReturn() As String
Dim Rowcount As Long
Dim Rowcount_m As Long
Dim Rowcount_cq As Long
Dim sCheck_id As String
Dim sORG_NAME As String
Dim sPrv_name As String
Dim sCheck_day As String
Dim sCheck_month As String
Dim sCheck_year As String
Dim sCash_amt As String
Dim sCoin_amt As String
Dim sCheque_qty As String
Dim sCheque_amt As String
Dim sTotal_amt As String
Dim sAdvance_amt As String
Dim sRemark As String

Private Enum col
   MONEY_TYPE = 0
   MONEY_AMT
   QTY
   AMT
   count
End Enum

Private Enum COL_CHQ
   CHEQUE_NO
   BANK_NAME
   branch_name
   DISPENSER_NAME
   CHEQUE_AMT
   count
End Enum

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
   Set mCArray = Nothing
   Set mCArrayChq = Nothing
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

Private Function clsReport_ExcelPrint(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errCode As Long) As Boolean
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

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle

'   Set mcgrdArray = New CgrdArray

   If Not GetData(errCode) Then
      Previews = False
      Call mvsp.CloseSaveFile
      GoTo BEFORE_EXIT
   End If
   Call PrintDetail
      Previews = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim tblBorder As TableBorderSettings
   Dim pcol() As Long
   Dim blnFBold As Boolean
   Dim intFSize As Integer

   With mvsp
      If .CurrentPage <> 1 Then
         .CancelPrintFile = True
      End If

      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP
      .TableBorder = tbNone

      Call FreeLine(mvsp)
      If Not mblnNewPage Then Exit Sub
      Call DrawLineHorizonSpecial(mvsp, pcol(), "^85|^15;", 2, 2)
      Call .AddTable("^!85|^!15;", "", "|แบบ EF28;", pcol())
      Call DrawLineHorizonSpecial(mvsp, pcol(), "^85|^15;", 2, 2)

      Call PrintReportHeader(mvsp, TITLE_NAME2, "", "", .FontSize, fmtHeader2:="<30|^30|>40;", bStartOnTop:=False)

      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

      Call FreeLine(mvsp)
      Call .AddTable("^10|<45|>15|<30;", "", "ส่วนราชการ|" & sORG_NAME & "|จังหวัด/อำเภอ|" & sPrv_name & "|;", pcol())
      Call DrawDotUnderLine(mvsp, "^10|<50|>10|<30;", 2, 75)
      Call DrawDotUnderLine(mvsp, "^10|<45|>15|<30;", 4, 75)
      
      Call .AddTable("^10|<15|>10|<30|>5|<30;", "", "ประจำวันที่|" & sCheck_day & "|เดือน|" & sCheck_month & "|พ.ศ.|" & sCheck_year & "|;", pcol())
      Call DrawDotUnderLine(mvsp, "^10|<20|>5|<30|>5|<30;", 2, 75)
      Call DrawDotUnderLine(mvsp, "^10|<15|>10|<30|>5|<30;", 4, 75)
      Call DrawDotUnderLine(mvsp, "^10|<15|>10|<30|>5|<30;", 6, 75)
      Call FreeLine(mvsp)

      .CancelPrintFile = False

   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim sMoneyType As String
   Dim dSum As Double
   Dim dMoney_AMT As Double
   Dim chequeCount As Long

   GetData = False

   Set mCArray = New CgrdArray
   Set mCArrayChq = New CgrdArray
   Call mCArray.Init(col.count)
   Call mCArrayChq.Init(COL_CHQ.count)
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHECK_DATE", DateDMY2YMD(mParam("CHECK_DATE"))) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR314", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

'   Output Data
   ReDim pData(0 To col.count - 1) As String

   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))

   sCheck_id = SASDGetValue(gSaSc, rcode, "CHECK_ID")
   sORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   sPrv_name = SASDGetValue(gSaSc, rcode, "PRV_NAME")
   sCheck_day = SASDGetValue(gSaSc, rcode, "CHECK_DAY")
   sCheck_month = SASDGetValue(gSaSc, rcode, "CHECK_MONTH")
   sCheck_year = SASDGetValue(gSaSc, rcode, "CHECK_YEAR")
   sCash_amt = SASDGetValue(gSaSc, rcode, "CASH_AMT")
   sCoin_amt = SASDGetValue(gSaSc, rcode, "COIN_AMT")
   sCheque_qty = SASDGetValue(gSaSc, rcode, "CHEQUE_QTY")
   sCheque_amt = SASDGetValue(gSaSc, rcode, "CHEQUE_AMT")
   sTotal_amt = SASDGetValue(gSaSc, rcode, "TOTAL_AMT")
   sAdvance_amt = SASDGetValue(gSaSc, rcode, "ADVANCE_AMT")
   sRemark = SASDGetValue(gSaSc, rcode, "REMARK")

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub PrintDetail()
On Error GoTo ErrHandle
   Dim pic As IPictureDisp
   Dim i As Long
   Dim strprint As String
   Dim splitItems() As String
   Dim pcol() As Long
   Dim errCode As Long
   Dim strFormat As String
   Dim strFormat2 As String
   Dim strFormat3 As String
   Dim strFormat4 As String

   Dim curY As Double
   Dim CurY2 As Double
   Dim curY_ver As Double
   Dim dblLastY As Double
   Dim txtHi As Double
   Dim Row_id As Integer
   Dim strTmp As String
   Dim strType As String
   Dim strMtype As String
   Dim sMoneyType As String

   C_HEAD_FILE_FORMAT = "<100;"
   COLUMN_FORMAT = "<50|>20|^5|<!25;"
   DETAIL_FORMAT = "^20|^10|>10|^13|^13|^!14|>!20;"

     With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = 400
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL

      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight

'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL

         .TableBorder = tbAll
         strprint = "|รายการ| จำนวนเงิน||หมายเหตุ" & ";"
         Call .AddTable("^0|^50|^15|^5|^30;", "", strprint, pcol())

         mTmpLine = .currentY

         strprint = "|ธนบัตร|"
         If val(sCash_amt) <> 0 Then
            splitItems = Split(Format_Money(sCash_amt, , , , "-"), ".")
            Select Case UBound(splitItems)
            Case 0
               strprint = strprint & "-|-||" & ";"
            Case 1
               strprint = strprint & splitItems(0) & "|" & splitItems(1) & "||" & ";"
            End Select
         Else
            strprint = strprint & "-|-||" & ";"
         End If

         .TableBorder = tbColumns
         Call .AddTable("^0|<50|>15|>5|<!30;", "", strprint, pcol())
         
         strprint = "|เหรียญกษาปณ์|"
         If val(sCoin_amt) <> 0 Then
            splitItems = Split(Format_Money(sCoin_amt, , , , "-"), ".")
            Select Case UBound(splitItems)
            Case 0
               strprint = strprint & "-|-||" & ";"
            Case 1
               strprint = strprint & splitItems(0) & "|" & splitItems(1) & "||" & ";"
            End Select
         Else
            strprint = strprint & "-|-||" & ";"
         End If

         .TableBorder = tbColumns
         Call .AddTable("^0|<50|>15|>5|<!30;", "", strprint, pcol())

         strprint = "|เช็ค                              "
         If val(sCheque_qty) <> 0 Then
            strprint = strprint & sCheque_qty
         End If
         strprint = strprint & "                              ฉบับ|"
         
         If val(sCheque_amt) <> 0 Then
            splitItems = Split(Format_Money(sCheque_amt, , , , "-"), ".")
            Select Case UBound(splitItems)
            Case 0
               strprint = strprint & "-|-||" & ";"
            Case 1
               strprint = strprint & splitItems(0) & "|" & splitItems(1) & "||;"
            End Select
         Else
            strprint = strprint & "-|-||" & ";"
         End If

         .TableBorder = tbColumns
         Call .AddTable("^0|<50|>15|>5|<!30;", "", strprint, pcol())

         strprint = "|อื่น ๆ (ระบุชื่อ)............................................................................................||||" & ";"
         .TableBorder = tbColumns
         Call .AddTable("^0|<50|>15|>5|<!30;", "", strprint, pcol())

         strprint = "|                  ...........................................................................................||||" & ";"
         .TableBorder = tbColumns
         Call .AddTable("^0|<50|>15|>5|<!30;", "", strprint, pcol())

         strprint = "|                  ...........................................................................................||||" & ";"
         .TableBorder = tbColumns
         Call .AddTable("^0|<50|>15|>5|<!30;", "", strprint, pcol())

         strprint = "|||||" & ";"
         .TableBorder = tbColumns
         Call .AddTable("^0|<50|>15|>5|<!30;", "", strprint, pcol())

         strprint = "|||||" & ";"
         .TableBorder = tbColumns
         Call .AddTable("^0|<50|>15|>5|<!30;", "", strprint, pcol())

         strprint = "|||||" & ";"
         .TableBorder = tbColumns
         Call .AddTable("^0|<50|>15|>5|<!30;", "", strprint, pcol())

         strprint = "|                              รวมทั้งสิ้น                                             บาท|"
         If val(sTotal_amt) <> 0 Then
            splitItems = Split(Format_Money(sTotal_amt, , , , "-"), ".")
            Select Case UBound(splitItems)
            Case 0
               strprint = strprint & "-|-||" & ";"
            Case 1
               strprint = strprint & splitItems(0) & "|" & splitItems(1) & "||" & ";"
            End Select
         Else
            strprint = strprint & "-|-||" & ";"
         End If

         .TableBorder = tbColumns
         Call DrawLineHorizonSpecial(mvsp, pcol, "^0|<50|>15|>5|<!30;", 3, 4)
         Call .AddTable("^0|<50|>15|>5|<!30;", "", strprint, pcol())
         Call DrawLineHorizonSpecial(mvsp, pcol, "^0|<50|>15|>5|<!30;", 1, 5)

         Call FreeLine(mvsp, 2)

         .TableBorder = tbNone
         strprint = "จำนวนเงิน (ตัวอักษร)|" & ConvertBathtoString(val(UnFormat_Number(sTotal_amt))) & ";"
         Call .AddTable(">40|<60;", "", strprint, pcol())
         Call DrawDotUnderLine(mvsp, ">40|<60;", 2, 75)
         Call FreeLine(mvsp)
         strprint = "(ลงชื่อ)||เจ้าหน้าที่การเงิน" & ";"
         Call .AddTable(">35|^50|<15;", "", strprint, pcol())
         Call DrawDotUnderLine(mvsp, ">35|^50|<15;", 2, 75)
         Call FreeLine(mvsp)
         strprint = "(ลงชื่อ)||หัวหน้ากองคลัง" & ";"
         Call .AddTable(">35|^50|<15;", "", strprint, pcol())
         Call DrawDotUnderLine(mvsp, ">35|^50|<15;", 2, 75)
         Call FreeLine(mvsp)
         .TableBorder = tbBottom
         Call .AddTable("^70|^30;", "", "||;", pcol())

         Call FreeLine(mvsp)
         .TableBorder = tbNone
         strprint = "|คณะกรรมการเก็บรักษาเงินได้ตรวจนับเงินและหลักฐานแทนตัวเงินถูกต้องตามรายการข้างต้นแล้วจึงได้นำเงินเข้าเก็บรักษาไว้ในตู้นิรภัย|" & ";"
         Call .AddTable(">5|<95;", "", strprint, pcol())
         Call FreeLine(mvsp, 2)

         .TableBorder = tbNone
         Call DrawDotUnderLine(mvsp, "^30|>5|^30|>5|^30;", 1, 75)
         Call DrawDotUnderLine(mvsp, "^30|>5|^30|>5|^30;", 3, 75)
         Call DrawDotUnderLine(mvsp, "^30|>5|^30|>5|^30;", 5, 75)
         strprint = "กรรมการ||กรรมการ||กรรมการ|" & ";"
         Call .AddTable("^30|>5|^30|>5|^30;", "", strprint, pcol())

         Call FreeLine(mvsp, 3)
         Call DrawDotUnderLine(mvsp, "^30|>5|^30|>5|^30;", 3, 75)
         strprint = "||หัวหน้าส่วนราชการ|||" & ";"
         Call .AddTable("^30|>5|^30|>5|^30;", "", strprint, pcol())

         Call FreeLine(mvsp)
         .TableBorder = tbBottom
         Call .AddTable("^70|^30;", "", "||;", pcol())

         Call FreeLine(mvsp)
          .TableBorder = tbNone
   
         strprint = "|ข้าพเจ้าได้รับเงินและเอกสารแทนตัวเงิน ตามรายละเอียดข้างต้นนี้ไปแล้ว|" & ";"
         Call .AddTable(">15|<85;", "", strprint, pcol())
         Call FreeLine(mvsp)
         
         strprint = "เมื่อวันที่||เดือน||พ.ศ.||" & ";"
         Call .AddTable(">10|<15|>10|<30|>5|<30;", "", strprint, pcol())
         Call DrawDotUnderLine(mvsp, ">10|<20|>5|<30|>5|<30;", 2, 75)
         Call DrawDotUnderLine(mvsp, ">10|<20|>5|<30|>5|<30;", 4, 75)
         Call DrawDotUnderLine(mvsp, ">10|<20|>5|<30|>5|<30;", 6, 75)

         Call FreeLine(mvsp, 2)
         strprint = "ลงชื่อ||เจ้าหน้าที่การเงิน" & ";"
         Call .AddTable(">45|>40|>15;", "", strprint, pcol())
         Call DrawDotUnderLine(mvsp, ">45|>44|>11;", 2, 75)
         Call FreeLine(mvsp)
         
         .currentY = mTmpLine
         .TableBorder = tbColumns
         strprint = "||||" & sRemark & ";"
         'Call .AddTable("^0|<50|>15|<5|<30;", "", strprint, pcol())
         Call .AddTable_MAdj("^0|<50|>15|<5|<30;", strprint, pcol, "0|0|0|0|0.95")

      .EndDoc
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub FreeLine(pVSP As SVSP, Optional ByVal pLINE As Integer = 1)
On Error GoTo ErrHandle
   Dim i As Integer
   For i = 1 To pLINE
      Call pVSP.FreeLine
   Next i
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FreeLine")
   Err.Raise gErrhandler.LastErrNo, "FreeLine", gErrhandler.LastErrMsg
End Sub
