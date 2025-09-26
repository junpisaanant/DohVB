VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR125"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR125"
Private Const SCREEN_ID = "ACCR125"
Private Const TITLE_NAME = "ใบสำคัญเจ้าหนี้ (EF10)"
Private Const C_ORIENTATION = orPortrait

Private Const HEADER_LINE1 As String = "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง"
Private Const HEADER_LINE2 As String = "ใบสำคัญเจ้าหนี้"

Private mCArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1

Private mParam As New Collection

Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean

Private m_PWidth As Long
Private m_LWidth As Long

Private mBudgetYear As String
Private mOrgID As String
Private mDateFr As String
Private mDateTo As String

Private mCArrayH As CgrdArray
Private mCArrayD As CgrdArray
Private mCArrayR As CgrdArray
Private mCollectDetail As Collection
Private mCollectRef As Collection

Private Enum HCOL
   C_ORG_NAME = 0
   C_ORG_CODE
   C_BUDGET_YEAR
   C_JOURNAL_NO
   C_MONTH
   C_SUPPLIER_NAME
   C_ADDRESS
   C_DEBIT_BUDGET_NAME
   C_COUNT
End Enum

Private Enum REF_COL
   C_REF_DOC_NO = 0
   C_DEBIT_DATE
   C_REMARK
   C_DEBIT_AMT
   C_VAT_AMT
   C_TOTAL_AMT
   C_REQ_NO
   C_COUNT
End Enum

Private BudgetPeriod(1 To 12) As String

Private Enum DCOL
   C_ACC_CODE = 0
   C_DR_AMT
   C_COUNT
End Enum

Public Property Let P_BUDGET_YEAR(pBudgetYear As String)
   mBudgetYear = pBudgetYear
End Property

Public Property Let P_ORG_ID(pOrgID As String)
   mOrgID = pOrgID
End Property

Public Property Let P_DATE_FROM(pDateFr As String)
   mDateFr = pDateFr
End Property

Public Property Let P_DATE_TO(pDateTo As String)
   mDateTo = pDateTo
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   BudgetPeriod(1) = "04"
   BudgetPeriod(2) = "05"
   BudgetPeriod(3) = "06"
   BudgetPeriod(4) = "07"
   BudgetPeriod(5) = "08"
   BudgetPeriod(6) = "09"
   BudgetPeriod(7) = "10"
   BudgetPeriod(8) = "11"
   BudgetPeriod(9) = "12"
   BudgetPeriod(10) = "01"
   BudgetPeriod(11) = "02"
   BudgetPeriod(12) = "03"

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

   Set mCArrayH = New CgrdArray
   Set mCArrayD = New CgrdArray
   Set mCArray = New CgrdArray
     
   Call GetData(errCode)
   
   If errCode = RET_OK Or errCode = RET_DATA_NOT_FOUND Then
     Call PrintDetail
     Previews = True
   End If
   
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

Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long

Dim HColCnt As Long
Dim HRecCnt As Long

Dim RRowCnt As Long
Dim RRecCnt As Long

Dim DRowCnt As Long
Dim DRecCnt As Long

Dim sServiceName As String

Dim clsH As clsPipeData
Dim clsD As clsPipeData
Dim clsR As clsPipeData

Dim RowCount As Long

GetData = False

   sServiceName = "A1_RepACCR125"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATE_FROM", mParam("DATE_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATE_TO", mParam("DATE_TO")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   HRecCnt = val(SASDGetValue(gSaSc, rcode, "RECORD_COUNT"))
   HColCnt = val(SASDGetValue(gSaSc, rcode, "HCOL_CNT"))
   
   Set clsH = New clsPipeData
   Set mCArrayH = New CgrdArray
   Set mCArrayD = New CgrdArray
   Set mCArrayR = New CgrdArray
   Set mCollectDetail = New Collection
   Set mCollectRef = New Collection
   
   Call mCArrayH.init(HColCnt)
   Call mCArrayR.init(REF_COL.C_COUNT)
   Call mCArrayD.init(DCOL.C_COUNT)
   
   Call clsH.init(gSaSc, RowPipe, HRecCnt, HColCnt, rcode)

   ReDim pData(0 To HColCnt) As String
   
   For i = 0 To HRecCnt - 1
      With clsH
         Call .SetValue(i, "RPT125")
         
         pData(HCOL.C_ORG_NAME) = .GetValue(i)
         pData(HCOL.C_ORG_CODE) = .GetValue(i)
         pData(HCOL.C_BUDGET_YEAR) = .GetValue(i)
         pData(HCOL.C_JOURNAL_NO) = .GetValue(i)
         pData(HCOL.C_MONTH) = .GetValue(i)
         pData(HCOL.C_SUPPLIER_NAME) = .GetValue(i)
         pData(HCOL.C_ADDRESS) = .GetValue(i)
         pData(HCOL.C_DEBIT_BUDGET_NAME) = .GetValue(i)
         mCArrayH.Add pData
         
         'ส่วนรายละเอียดใบแจ้งหนี้
         RRowCnt = val(SASDGetValue(gSaSc, rcode, "REF_CNT[" & i & "]"))
         Set clsR = New clsPipeData
         Set mCArrayR = New CgrdArray
         
         Call mCArrayR.init(REF_COL.C_COUNT)
         Call clsR.init(gSaSc, ColumnPipe, RRowCnt, REF_COL.C_COUNT, rcode)
         ReDim pData(0 To REF_COL.C_COUNT) As String
         
         With clsR
            Call .SetValue(REF_COL.C_REF_DOC_NO, "REF_DOC_NO[" & i & "]")
            Call .SetValue(REF_COL.C_DEBIT_DATE, "DEBIT_DATE[" & i & "]")
            Call .SetValue(REF_COL.C_REMARK, "REMARK[" & i & "]")
            Call .SetValue(REF_COL.C_DEBIT_AMT, "DEBIT_AMT[" & i & "]")
            Call .SetValue(REF_COL.C_VAT_AMT, "VAT_AMT[" & i & "]")
            Call .SetValue(REF_COL.C_TOTAL_AMT, "TOTAL_AMT[" & i & "]")
            Call .SetValue(REF_COL.C_REQ_NO, "REQ_NO[" & i & "]")

            For j = 0 To RRowCnt - 1
               pData(REF_COL.C_REF_DOC_NO) = .GetValue(REF_COL.C_REF_DOC_NO)
               pData(REF_COL.C_DEBIT_DATE) = .GetValue(REF_COL.C_DEBIT_DATE)
               pData(REF_COL.C_REMARK) = .GetValue(REF_COL.C_REMARK)
               pData(REF_COL.C_DEBIT_AMT) = .GetValue(REF_COL.C_DEBIT_AMT)
               pData(REF_COL.C_VAT_AMT) = .GetValue(REF_COL.C_VAT_AMT)
               pData(REF_COL.C_TOTAL_AMT) = .GetValue(REF_COL.C_TOTAL_AMT)
               pData(REF_COL.C_REQ_NO) = .GetValue(REF_COL.C_REQ_NO)
               mCArrayR.Add pData
            Next j
            
            mCollectRef.Add mCArrayR
         End With
         
         'ส่วนรายละเอียดผังบัญชี
         DRowCnt = val(SASDGetValue(gSaSc, rcode, "DROW_CNT[" & i & "]"))
         Set clsD = New clsPipeData
         Set mCArrayD = New CgrdArray
         
         Call mCArrayD.init(DCOL.C_COUNT)
         Call clsD.init(gSaSc, ColumnPipe, DRowCnt, DCOL.C_COUNT, rcode)
         ReDim pData(0 To DCOL.C_COUNT) As String
         
         With clsD
            Call .SetValue(DCOL.C_ACC_CODE, "ACC_CODE[" & i & "]")
            Call .SetValue(DCOL.C_DR_AMT, "DR_AMT[" & i & "]")
            
            For j = 0 To DRowCnt - 1
               pData(DCOL.C_ACC_CODE) = .GetValue(DCOL.C_ACC_CODE)
               pData(DCOL.C_DR_AMT) = .GetValue(DCOL.C_DR_AMT)
               mCArrayD.Add pData
            Next j
            
            mCollectDetail.Add mCArrayD
         End With
      End With
      
         ReDim pData(0 To HColCnt) As String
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

Private Sub PrintDetail()
On Error GoTo ErrHandle
Dim pic As IPictureDisp
Dim i As Long
Dim j As Long
Dim k As Long
Dim strType As String
Dim chkType As String

Dim strprint As String
Dim strFormat As String

Dim pcol() As Long

Dim dblLastY As Double
Dim dblLastY2 As Double

Dim debitAmt As Double
Dim vatAmt As Double
Dim totalAmt As Double

Dim sFontName As String
Dim sFontSize As Integer
Dim sFontBold As String

Dim pPenStyle As Integer

      With mvsp
         .Orientation = C_ORIENTATION
         If mParam("SERVICE") = "125" Then .Orientation = orPortrait
         
         .MarginTop = G_MARGINTOP
         .MarginBottom = G_MARGINBOTTOM
         .MarginLeft = G_MARGINLEFT - 300
         .MarginRight = G_MARGINRIGHT - 300
         
         m_PWidth = .PageWidth
         m_LWidth = m_PWidth - .MarginLeft - .MarginRight
         
         .currentY = .MarginTop
            
'/////////////////////////////////StartDoc//////////////////////////////////////
      
         .StartDoc (True)
            sFontName = G_FONTNAMEDETAIL
            sFontSize = 12
            sFontBold = G_FONTBOLDDETAIL
            .FontName = sFontName
            .FontSize = sFontSize
            .FontBold = sFontBold
            
            For i = 1 To mCArrayH.ItemCount
               
               '1st Line
               strprint = "|หน่วยงาน|" & mCArrayH(i, HCOL.C_ORG_NAME) & "|รหัสหน่วยงาน|" & mCArrayH(i, HCOL.C_ORG_CODE) & "||"
               strFormat = "<6|<8|^35|<11|^35|<6;"
               Call .AddTable(strFormat, "", strprint, pcol())
               
               pPenStyle = .penStyle
               .penStyle = psDot
               
               dblLastY = .currentY
               .currentY = .currentY - 100
               
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 3, 3)
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 5, 5)
               
               .currentY = dblLastY
               .penStyle = pPenStyle
               
               '2nd Line
               strprint = "|งวดที่|" & BudgetPeriod(val(mCArrayH(i, HCOL.C_MONTH))) & " - " & LongMonthTH(val(mCArrayH(i, HCOL.C_MONTH))) & "|ปีงบประมาณ|" & mCArrayH(i, HCOL.C_BUDGET_YEAR) & "||"
               strFormat = "<6|<8|^35|<11|^35|<6;"
               Call .AddTable(strFormat, "", strprint, pcol())
               
               pPenStyle = .penStyle
               .penStyle = psDot
               
               dblLastY = .currentY
               .currentY = .currentY - 100
               
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 3, 3)
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 5, 5)
               
               .currentY = dblLastY
               .penStyle = pPenStyle

               '3rd Line
               strprint = "|เลขที่|" & mCArrayH(i, HCOL.C_JOURNAL_NO) & "|"
               strFormat = "<6|<8|<81|<6;"
               Call .AddTable(strFormat, "", strprint, pcol())
               
               pPenStyle = .penStyle
               .penStyle = psDot
               
               dblLastY = .currentY
               .currentY = .currentY - 100
               
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 3, 3)
               
               .currentY = dblLastY
               .penStyle = pPenStyle
               
               '4th line
               strprint = "|ชื่อ|" & mCArrayH(i, HCOL.C_SUPPLIER_NAME) & "|"
               strFormat = "<6|<8|<81|<6;"
               Call .AddTable(strFormat, "", strprint, pcol())
               
               pPenStyle = .penStyle
               .penStyle = psDot
               
               dblLastY = .currentY
               .currentY = .currentY - 100
               
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 3, 3)
               
               .currentY = dblLastY
               .penStyle = pPenStyle
               
               '5th Line
               strprint = "|สถานที่อยู่|" & mCArrayH(i, HCOL.C_ADDRESS) & "|"
               strFormat = "<6|<8|<81|<6;"
               Call .AddTable(strFormat, "", strprint, pcol())
               
               pPenStyle = .penStyle
               .penStyle = psDot
               
               dblLastY = .currentY
               .currentY = .currentY - 100
               
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 3, 3)
               
               .currentY = dblLastY
               .penStyle = pPenStyle
               
               '------------ < TABLE HEADER > ------------
               .FreeLine
               Dim TableBorder As TableBorderSettings
               sFontSize = .FontSize
               .FontSize = 14
               .FontBold = True
               
               TableBorder = .TableBorder
               .TableBorder = tbNone

               strprint = "รายละเอียดใบแจ้งหนี้|"
               strFormat = "^100;"
               Call .AddTable(strFormat, "", strprint, pcol())

               .TableBorder = TableBorder
               .TableBorder = tbAll
               .FontSize = 12
               .FontBold = False

               strFormat = "^20|^11|^30|^14|^14|^14;"
               strprint = "เลขที่ใบแจ้งหนี้|วัน เดือน ปี|รายละเอียด|จำนวนเงิน|ภาษีหัก ณ ที่จ่าย|จำนวนเงินสุทธิ;"

               Call .AddTable(strFormat, "", strprint, pcol())
               
               Call CloneCGridArray(mCollectRef(i), mCArrayR)
               debitAmt = 0
               vatAmt = 0
               totalAmt = 0
               
               For j = 1 To mCArrayR.ItemCount
                  debitAmt = debitAmt + val(mCArrayR(j, REF_COL.C_DEBIT_AMT))
                  vatAmt = val(mCArrayR(j, REF_COL.C_VAT_AMT))
                  totalAmt = totalAmt + val(mCArrayR(j, REF_COL.C_TOTAL_AMT))
                  
                  strprint = ""
                  strprint = strprint & mCArrayR(j, REF_COL.C_REF_DOC_NO) & "|"
                  strprint = strprint & ThaiShortDate(mCArrayR(j, REF_COL.C_DEBIT_DATE)) & "|"
                  strprint = strprint & mCArrayR(j, REF_COL.C_REMARK) & "|"
                  strprint = strprint & Format_Money(mCArrayR(j, REF_COL.C_DEBIT_AMT)) & "|"
                  strprint = strprint & "-|"
                  strprint = strprint & Format_Money(mCArrayR(j, REF_COL.C_TOTAL_AMT)) & ";"
                  strFormat = "<20|^11|<30|>14|>14|>14;"
                 Call .AddTable(strFormat, "", strprint, pcol())
               Next j
'               strprint = ""
'               strprint = strprint & mCArrayH(i, HCOL.C_REF_DOC_NO) & "|"
'               strprint = strprint & ThaiShortDate(mCArrayH(i, HCOL.C_DEBIT_DATE)) & "|"
'               strprint = strprint & mCArrayH(i, HCOL.C_REMARK) & "|"
'               strprint = strprint & Format_Money(mCArrayH(i, HCOL.C_DEBIT_AMT)) & "|"
'               strprint = strprint & Format_Money(mCArrayH(i, HCOL.C_VAT_AMT)) & "|"
'               strprint = strprint & Format_Money(mCArrayH(i, HCOL.C_TOTAL_AMT)) & ";"
'               strFormat = "<20|^11|<30|>14|>14|>14;"
'               Call .AddTable(strFormat, "", strprint, pcol())
'
               'Free Table
               For k = j To 11
                  Call .AddTable(strFormat, "", "|||||", pcol())
               Next k

               strFormat = "<20|^11|^30|>14|>14|>14;"
               totalAmt = debitAmt - vatAmt
               Call .AddTable(strFormat, "", "||รวม|" & Format_Money(str(debitAmt)) & "|" & Format_Money(str(vatAmt)) & "|" & Format_Money(str(totalAmt)), pcol())

               .FreeLine
'               .FreeLine
                                        
               '------------ < TABLE DETAIL > ------------
               .TableBorder = tbNone
               .FontBold = True
               .FontSize = 14
           
               strFormat = "<15|^70|<15;"
               'Call DrawLineHorizonSpecial(mvsp, pCol(), strFormat, 2, 2)
               strprint = "|รายละเอียดผังบัญชี|"
               Call .AddTable(strFormat, "", strprint, pcol())
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 2, 2)

               dblLastY = .currentY

               strFormat = "<15|^70|<15;"
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 2, 2)
               strprint = "|ระบบธุรกิจ|"
               Call .AddTable(strFormat, "", strprint, pcol())
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 2, 2)
                          
               strFormat = "<15|^!35|^35|<15;"
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 2, 3)
               strprint = "|เลขที่บัญชี|บาท|"
               Call .AddTable(strFormat, "", strprint, pcol())
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 2, 3)
               
               .FontBold = False
               .FontSize = G_FONTSIZEDETAIL
               
               dblLastY2 = .currentY
               
               Call CloneCGridArray(mCollectDetail(i), mCArrayD)
               For j = 1 To mCArrayD.ItemCount
               
                  strFormat = "<15|^35|>35|<15;"
                  Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 2, 3)
                  strprint = "|" & mCArrayD(j, DCOL.C_ACC_CODE) & "|" & Format_Money(mCArrayD(j, DCOL.C_DR_AMT)) & "|"
                  Call .AddTable(strFormat, "", strprint, pcol())
                  Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 2, 3)
                  
               Next j
               
               If (mCArrayR.ItemCount + mCArrayD.ItemCount) < 18 Then
                    For k = j To 7
                       Call .AddTable(strFormat, "", "|||", pcol())
                       Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 2, 3)
                    Next k
                    
                    Call DrawLineVerticalSpecial(mvsp, pcol(), strFormat, 2, dblLastY, .currentY)
                    Call DrawLineVerticalSpecial(mvsp, pcol(), strFormat, 3, dblLastY2, .currentY)
                    Call DrawLineVerticalSpecial(mvsp, pcol(), strFormat, 4, dblLastY, .currentY)
                End If
                
               .FreeLine
               .FreeLine
               .FreeLine
               .FreeLine
               
               .TableBorder = tbNone
               pPenStyle = .penStyle
               .penStyle = psDot
            
               strFormat = "<5|<10|<35|<12|^35|<5;"
               strprint = "|ผู้จัดทำ|" & mCArrayH(i, HCOL.C_DEBIT_BUDGET_NAME) & "|เลขที่ฎีกา|" & mCArrayR(1, REF_COL.C_REQ_NO) & "|;"
               Call .AddTable(strFormat, "", strprint, pcol())
               
               dblLastY = .currentY
               .currentY = .currentY - 100
               
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 3, 3)
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 5, 5)
               
               .currentY = dblLastY
               
               .FreeLine

               strFormat = "<5|<10|^35|<12|^35|<5;"
               strprint = "|ผู้ตรวจสอบ||หลักฐานการจ่าย||;"
               Call .AddTable(strFormat, "", strprint, pcol())
               
               dblLastY = .currentY
               .currentY = .currentY - 100
               
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 3, 3)
               Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 5, 5)
               
               .currentY = dblLastY
               
               .penStyle = pPenStyle
               
               If (i < mCArrayH.ItemCount) Then .NewPage
            Next i
             
            'Call PrintOverlayPageNo(mvsp)
         .EndDoc
   
         
'///////////////////////////////  EndDoc  ///////////////////////////////////
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub


Private Sub mvsp_EndPage()
'   Call PrintFooterGlobal(mvsp, SCREEN_ID)
End Sub

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle
Dim TextAlign As TextAlignSettings
Dim blnFItalic As Boolean
Dim blnFUnderLine As Boolean
Dim blnFBold As Boolean
Dim intFSize As Integer
Dim tblBorder As TableBorderSettings
Dim strTmp As String
Dim strDate As String
Dim pcol() As Long
Dim strFormat As String
Dim dblLastCurY As Long

   Call PrintHeader
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim tblBorder As TableBorderSettings
   Dim pcol() As Long
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   
   Dim TmpY_BF As Double
   Dim TmpY_AF As Double
   Dim TmpFontSize As Long
   
   With mvsp
   
      .FontName = G_FONTNAMEHEADER
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      Call .FreeLine
      If Not mblnNewPage Then Exit Sub
      Call DrawLineHorizonSpecial(mvsp, pcol(), "^85|^15;", 2, 2)
      Call .AddTable("^!85|^!15;", "", "|แบบ EF10;", pcol())
      Call DrawLineHorizonSpecial(mvsp, pcol(), "^85|^15;", 2, 2)
      
      'Call PrintHeaderGlobal(mvsp, HEADER_LINE1, HEADER_LINE2, "", , , , , , , False, False)
      Call PrintHeaderGlobal(mvsp, HEADER_LINE1, HEADER_LINE2, "", , , , , , , False, True)

   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

