VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR511"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Implements clsReport

Private Const TITLE_NAME As String = "รายงานแบบ EF18 (รายวันทั่วไป)"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2 As String
Private DETAIL_FORMAT  As String

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private SCREEN_ID As String
Private MODULE_NAME As String
Dim strprint As String
Dim pcol() As Long
Dim OldEQTypeCode As String
Dim OldRentCode As String

Private Enum col
   C_ORG_NAME
   C_JOURNAL_YEAR
   C_JOURNAL_MONTH
   C_JOURNAL_DAY
   C_JOURNAL_NO
   C_JOURNAL_DESCRIPTION
   C_JOURNAL_ID
   C_ACC_NAME
   C_ACC_CODE
   C_DR_AMT
   C_CR_AMT
   C_ORDER_NO
   C_COUNT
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

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle


'      Call PrintFooterGlobal(mvsp, SCREEN_ID)
   Call DrawLineHorizonSpecial(mvsp, pcol, "<100|;", 1, 1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strBudget As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strFormat As String
   With mvsp


      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub

      ' ======= Default Report Head  ================

      .TableBorder = tbNone

      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP

      HEAD_FORMAT = "<25|^50|>!17|^!8;"
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!92|^!8|;", 2, 2)
      .StartTable
         Call .AddTable(HEAD_FORMAT, "", "|" & EF_HEADER & "||แบบ EF18", pcol())
         Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 4)
      .EndTable
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!92|^!8|;", 2, 2)
      
      
      strDate = "วันที่พิมพ์ : " & GetServerUserDate(True)
      .StartTable
        HEAD_FORMAT = "<25|^50|>25;"
        Call .AddTable(HEAD_FORMAT, "", "|รายวันทั่วไป|", pcol())
        Call .AddTable_MAdj(HEAD_FORMAT, "||" & strDate & ";", pcol(), "0|0|1.6|;")
        
        Call .TableCell(False, tcFontBold, 2, 3)
        Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 2, 3)
        Call .TableCell(taRightTop, tcAlign, 2, 3)
      .EndTable
      
      Call .FreeLine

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
Dim dblTmpCurY As Double

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub


   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbNone
   
   HEAD_FORMAT = ">10|<30|>10|<30|^20;"
   strprint = "ชื่อหน่วยงาน|" & mParam("ORG_NAME") & "|หน้าบัญชี||"
   Call mvsp.AddTable_MAdj(HEAD_FORMAT, strprint, pcol, "")
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 2)
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 4)
   
   mvsp.FreeLine
   
   mvsp.TableBorder = tbColumns
   
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 8)
   dblTmpCurY = mvsp.currentY
   strprint = "ปี||เลขที่เอกสาร|รายการ|เลขที่บัญชี|เดบิต||เครดิต"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 1)
   strprint = "เดือน|วัน|||||"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strprint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 8)
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 1, dblTmpCurY, mvsp.currentY)

BEFORE_EXIT:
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
Dim RowCount As Long
Dim pData(0 To col.C_COUNT) As String
Dim i As Long
Dim strprint As String
Dim pcol() As Long
Dim cls As clsPipeData

   GetData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_TYPE", mParam("REF_DOC_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_MONTH", mParam("TB_MM_MONTH")) Then GoTo BEFORE_EXIT
   
   If mParam("JOURNAL_DATE_FR") <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE_FR", DateDMY2YMD(mParam("JOURNAL_DATE_FR"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE_TO", DateDMY2YMD(mParam("JOURNAL_DATE_TO"))) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "A5_RepACCR511", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, col.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(col.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(col.C_JOURNAL_YEAR, "JOURNAL_YEAR")
   Call cls.SetValue(col.C_JOURNAL_MONTH, "JOURNAL_MONTH")
   Call cls.SetValue(col.C_JOURNAL_DAY, "JOURNAL_DAY")
   Call cls.SetValue(col.C_JOURNAL_NO, "JOURNAL_NO")
   Call cls.SetValue(col.C_JOURNAL_DESCRIPTION, "JOURNAL_DESCRIPTION")
   Call cls.SetValue(col.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(col.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(col.C_DR_AMT, "DR_AMT")
   Call cls.SetValue(col.C_CR_AMT, "CR_AMT")
   Call cls.SetValue(col.C_ORDER_NO, "ORDER_NO")
   Call cls.SetValue(col.C_JOURNAL_ID, "JOURNAL_ID")
 
   Call mArray.Init(col.C_COUNT)
   For i = 0 To RowCount - 1
      pData(col.C_ORG_NAME) = cls.GetValue(col.C_ORG_NAME)
      pData(col.C_JOURNAL_YEAR) = cls.GetValue(col.C_JOURNAL_YEAR)
      pData(col.C_JOURNAL_MONTH) = cls.GetValue(col.C_JOURNAL_MONTH)
      pData(col.C_JOURNAL_DAY) = val(cls.GetValue(col.C_JOURNAL_DAY))
      pData(col.C_JOURNAL_NO) = cls.GetValue(col.C_JOURNAL_NO)
      pData(col.C_JOURNAL_DESCRIPTION) = cls.GetValue(col.C_JOURNAL_DESCRIPTION)
      pData(col.C_ACC_NAME) = cls.GetValue(col.C_ACC_NAME)
      pData(col.C_ACC_CODE) = cls.GetValue(col.C_ACC_CODE)
      pData(col.C_DR_AMT) = Format_Money(cls.GetValue(col.C_DR_AMT))
      pData(col.C_CR_AMT) = Format_Money(cls.GetValue(col.C_CR_AMT))
      pData(col.C_ORDER_NO) = cls.GetValue(col.C_ORDER_NO)
      pData(col.C_JOURNAL_ID) = cls.GetValue(col.C_JOURNAL_ID)
      
      pData(col.C_JOURNAL_MONTH) = pData(col.C_JOURNAL_YEAR) & " " & ShortMonthTH(val(pData(col.C_JOURNAL_MONTH)))

      mArray.Add pData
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


Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim dblTextHieght As Double
Dim strDetail As String
Dim strTmpMonth As String
Dim strTmpDay As String
Dim strMoney() As String
Dim tmpMoneyType As String
Dim tmpJRID As String
Dim dblTmpY As Double
Dim hasAmt As Boolean

   Operate = False
      With mvsp
      HEAD_FORMAT = "<5|<5|^50|<10|^30;"
      DETAIL_FORMAT = "^!0|^6|^4|^12|<35|^8|>14|^3|>14|^!3;"
      COLUMN_FORMAT = "^10|^0|^12|^35|^8|^17|^0|^!17;"
      COLUMN_FORMAT2 = "^6|^4|^12|^35|^8|^17|^!17;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION

      Call GetData(errcode)

'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbColumns
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If

         For i = 1 To mArray.ItemCount
           hasAmt = False
            If strTmpMonth <> mArray(i, col.C_JOURNAL_MONTH) Then
               strDetail = "|" & mArray(i, col.C_JOURNAL_MONTH) & "|" & mArray(i, col.C_JOURNAL_DAY)
               strTmpMonth = mArray(i, col.C_JOURNAL_MONTH)
               strTmpDay = mArray(i, col.C_JOURNAL_DAY)
            Else
               strDetail = "||"
'               If strTmpDay <> mArray(i, col.C_JOURNAL_DAY) Then
                If tmpJRID <> mArray(i, col.C_JOURNAL_ID) Then
                  strDetail = strDetail & mArray(i, col.C_JOURNAL_DAY)
                  strTmpDay = mArray(i, col.C_JOURNAL_DAY)
               End If
            End If
            
            If tmpJRID <> mArray(i, col.C_JOURNAL_ID) Then
               strDetail = strDetail & "|" & mArray(i, col.C_JOURNAL_NO)
            Else
               strDetail = strDetail & "|"
            End If
            
            If CDbl(Unformat_Money(mArray(i, col.C_DR_AMT))) <> 0 Then
               hasAmt = True
               strMoney = Split(mArray(i, col.C_DR_AMT), ".")
               
               If strMoney(1) = "00" Then
                  strMoney(1) = "-"
               End If
               
               If tmpMoneyType <> "DR" Then
                  strDetail = strDetail & "|Dr. "
               Else
                  strDetail = strDetail & "|     "
               End If
               
               strDetail = strDetail & mArray(i, col.C_ACC_NAME) & "|" & _
                                  mArray(i, col.C_ACC_CODE) & "|" & strMoney(0) & "|" & strMoney(1) & "||"
               
               tmpMoneyType = "DR"
               
            ElseIf CDbl(Unformat_Money(mArray(i, col.C_CR_AMT))) <> 0 Then
               hasAmt = True
               strMoney = Split(mArray(i, col.C_CR_AMT), ".")
               
               If strMoney(1) = "00" Then
                  strMoney(1) = "-"
               End If
               
               If tmpMoneyType <> "CR" Then
                  strDetail = strDetail & "|       Cr. "
               Else
                  strDetail = strDetail & "|            "
               End If


               strDetail = strDetail & mArray(i, col.C_ACC_NAME) & "|" & _
                                  mArray(i, col.C_ACC_CODE) & "|" & "||" & strMoney(0) & "|" & strMoney(1)
                                  
               tmpMoneyType = "CR"
            End If
                       
            If hasAmt = True Then
                dblTmpY = .currentY
                Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0|0|0|0|0.9|0|0|0|0|0")
                            
                If mArray(i, col.C_JOURNAL_ID) <> mArray(i + 1, col.C_JOURNAL_ID) Then
                   dblTmpY = .currentY
                   strDetail = "||||(" & mArray(i, col.C_JOURNAL_DESCRIPTION) & ")|||||"
                   Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0|0|0|0|0.9|0|0|0|0|0")
                   Call DrawLineHorizonSpecial(mvsp, pcol, "<100|;", 1, 1)
                   tmpMoneyType = ""
                End If
            End If
            
            tmpJRID = mArray(i, col.C_JOURNAL_ID)
         Next i
      
      .EndDoc
      
      Call PrintOverlayPageNo(mvsp, , 1250)
      
      End With

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function




