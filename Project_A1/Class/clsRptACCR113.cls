VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR113"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME As String = "รายงานสถานะการเงิน"
Private Const C_ORIENTATION = orPortrait

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT As String

Private isLastPage As Boolean

Private mCArray_Rev As CgrdArray
Private mCArray_Pay As CgrdArray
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

Private mRemainAmt As String
Private mLastMMRemainAmt As String
Private Enum COL_REV
   C_TYPE_REV
   C_DESCRIPTION
   C_AMT
   C_COUNT
End Enum

Private Enum COL_PAY
   C_BUDGET_DESC
   C_REQ_AMT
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

   Set mCArray_Rev = New CgrdArray
   Set mCArray_Pay = New CgrdArray
   If Not Operate(errCode) Then
      Previews = False
   Else
      Previews = True
   End If


   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mvsp_EndPage()
   On Error GoTo ErrHandle
   
   mvsp.CancelPrintFile = Not isLastPage
'   Call PrintFooterGlobal(mvsp, SCREEN_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mvsp_NewPage()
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
   Dim strTmp As String
   
   With mvsp
      If .CurrentPage <> 1 Then
         .CancelPrintFile = True
      End If

      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub

      ' ======= Default Report Head  ================

      .TableBorder = tbNone

      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP

      HEAD_FORMAT = "^100|;"
      Call .AddTable(HEAD_FORMAT, "", TITLE_NAME & "|", pcol())
      strprint = "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง ปีงบประมาณ " & mParam("BUDGET_YEAR") & "|"
      Call .AddTable(HEAD_FORMAT, "", strprint, pcol())
      
      If mParam("COND_TYPE") = "P" Then
         strTmp = "ตั้งแต่วันที่ 1 " & LongMonthTH(mParam("BUDGET_MONTH")) & " "
         If val(mParam("BUDGET_MONTH")) >= 10 Then
            strTmp = strTmp & val(mParam("BUDGET_YEAR")) - 1
         Else
            strTmp = strTmp & mParam("BUDGET_YEAR")
         End If
      Else
         strTmp = "ตั้งแต่วันที่ 1 ตุลาคม " & val(mParam("BUDGET_YEAR")) - 1
      End If
      strprint = strTmp & " - " & _
                  Mid$(GetLastDateOfMonth(mParam("BUDGET_MONTH"), mParam("BUDGET_YEAR")), 9, 2) & " " & _
                  LongMonthTH(mParam("BUDGET_MONTH")) & " "
      If val(mParam("BUDGET_MONTH")) >= 10 Then
         strprint = strprint & val(mParam("BUDGET_YEAR")) - 1
      Else
         strprint = strprint & mParam("BUDGET_YEAR")
      End If
      
      strprint = strprint & "|"
      Call .AddTable(HEAD_FORMAT, "", strprint, pcol())

      Call .FreeLine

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


Private Sub PrintHeader()
On Error GoTo ErrHandle


Dim pcol() As Long
Dim tbdTemp As TableBorderSettings

Dim sTableHead As String

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub


   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbNone
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RowCount As Long
Dim pData() As String
Dim i As Long
Dim pcol() As Long
Dim cls As clsPipeData

   GetData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_MONTH", mParam("BUDGET_MONTH")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COND_TYPE", mParam("COND_TYPE")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A1_RepACCR113", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mRemainAmt = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_AMT"))
   mLastMMRemainAmt = Format_Money(gSaSc.SASDGetValue(rcode, "LAST_MM_REMAIN_AMT"))
   If mParam("COND_TYPE") = "P" Then
      mRemainAmt = Format_Money(CStr(CDbl(Unformat_Money(mRemainAmt)) + CDbl(Unformat_Money(mLastMMRemainAmt))))
   End If
   
   '****************** รายรับ ******************
   RowCount = val(gSaSc.SASDGetValue(rcode, row_count))
   Call mCArray_Rev.init(COL_REV.C_COUNT)
   
   If RowCount = 0 Then
      GetData = True
      GoTo BEFORE_EXIT
   End If
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, columnpipe, RowCount, COL_REV.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL_REV.C_TYPE_REV, "TYPE_REV")
   Call cls.SetValue(COL_REV.C_DESCRIPTION, "DESCRIPTION")
   Call cls.SetValue(COL_REV.C_AMT, "AMT")

   ReDim pData(0 To COL_REV.C_COUNT)
   For i = 0 To RowCount - 1
      pData(COL_REV.C_TYPE_REV) = cls.GetValue(COL_REV.C_TYPE_REV)
      pData(COL_REV.C_DESCRIPTION) = cls.GetValue(COL_REV.C_DESCRIPTION)
      pData(COL_REV.C_AMT) = Format_Money(cls.GetValue(COL_REV.C_AMT))
      
      mCArray_Rev.Add pData
   Next i

   '****************** รายจ่าย ******************
   RowCount = val(gSaSc.SASDGetValue(rcode, ROW_COUNT_2))
   Call mCArray_Pay.init(COL_PAY.C_COUNT)
   
   If RowCount = 0 Then
      GetData = True
      GoTo BEFORE_EXIT
   End If
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, columnpipe, RowCount, COL_PAY.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL_PAY.C_BUDGET_DESC, "BUDGET_DESC")
   Call cls.SetValue(COL_PAY.C_REQ_AMT, "REQ_AMT")

   ReDim pData(0 To COL_PAY.C_COUNT)
   For i = 0 To RowCount - 1
      pData(COL_PAY.C_BUDGET_DESC) = cls.GetValue(COL_PAY.C_BUDGET_DESC)
      pData(COL_PAY.C_REQ_AMT) = Format_Money(cls.GetValue(COL_PAY.C_REQ_AMT))
      
      mCArray_Pay.Add pData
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


Private Function Operate(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim dblRevAmt1 As Double
Dim dblRevAmt2 As Double
Dim dbltotRevAmt As Double
Dim dblPayAmt As Double
Dim dblBalanceAmt As Double

Dim lngTmpCurY1 As Long
Dim lngTmpCurY2 As Long
Dim lngTmpCurY As Long

Dim strDetail As String
Dim strTmp As String
Dim bNoData As Boolean

   Operate = False
      With mvsp
      HEAD_FORMAT = "<5|<5|^50|<10|^30;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION

      'If Not GetData(errCode) Then Exit Function
      If Not GetData(errCode) Then bNoData = True
      
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbNone
      
         DETAIL_FORMAT = "<85|>15;"
         
         strDetail = "เงินคงเหลือยกมา 1 "
         If mParam("COND_TYPE") = "P" Then
            strTmp = LongMonthTH(mParam("BUDGET_MONTH")) & " "
            If val(mParam("BUDGET_MONTH")) >= 10 Then
               strTmp = strTmp & val(mParam("BUDGET_YEAR")) - 1
            Else
               strTmp = strTmp & mParam("BUDGET_YEAR")
            End If
         Else
            strTmp = "ตุลาคม " & val(mParam("BUDGET_YEAR")) - 1
         End If
         
         strDetail = strDetail & strTmp & " (บาท)" & "|" & mRemainAmt
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
         
         strDetail = "รายรับ :|"
         Call .AddTable_MAdj("<100|;", strDetail, pcol, "")
         
         DETAIL_FORMAT = "^5|<95;"
         strDetail = "|รายรับจากเงินงบประมาณ"
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
         
         dblRevAmt1 = 0
         dblRevAmt2 = 0
         dbltotRevAmt = 0
         dblPayAmt = 0
         dblBalanceAmt = 0

         For i = 1 To mCArray_Rev.ItemCount
            Select Case mCArray_Rev(i, COL_REV.C_TYPE_REV)
               Case 1, 2, 3
                  DETAIL_FORMAT = "^5|^5|<55|>15|^5|>15;"
                  strDetail = "||- " & mCArray_Rev(i, COL_REV.C_DESCRIPTION) & "|" & _
                                    mCArray_Rev(i, COL_REV.C_AMT) & "||"
                  dblRevAmt1 = dblRevAmt1 + CDbl(Unformat_Money(mCArray_Rev(i, COL_REV.C_AMT)))
                  lngTmpCurY1 = .currentY
               Case 4, 5
                  DETAIL_FORMAT = "^5|<60|>15|^5|>15;"
                  strDetail = "|" & mCArray_Rev(i, COL_REV.C_DESCRIPTION) & "|" & _
                                    mCArray_Rev(i, COL_REV.C_AMT) & "||"
                  dblRevAmt2 = dblRevAmt2 + CDbl(Unformat_Money(mCArray_Rev(i, COL_REV.C_AMT)))
                  lngTmpCurY2 = .currentY
            End Select

            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
         Next i
         
         dbltotRevAmt = dblRevAmt1 + dblRevAmt2
         
         lngTmpCurY = .currentY
         
         .currentY = lngTmpCurY1
         DETAIL_FORMAT = "^5|<60|>15|^5|>15;"
         strDetail = "||||" & Format_Money(str(dblRevAmt1))
         If Not bNoData Then
            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
            Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 3)
         End If
         
         .currentY = lngTmpCurY2
         DETAIL_FORMAT = "^5|<60|>15|^5|>15;"
         strDetail = "||||" & Format_Money(str(dblRevAmt2))
         If Not bNoData Then
            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
            Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 3)
            Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 5)
         End If
         
         .currentY = lngTmpCurY
         
         DETAIL_FORMAT = "<85|>15;"
         strDetail = "รวมรายรับ|" & Format_Money(str(dbltotRevAmt))
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
         
         .FreeLine
         
         strDetail = "รายจ่าย :|"
         Call .AddTable_MAdj("<100|;", strDetail, pcol, "")
         
         DETAIL_FORMAT = "^5|<80|>15;"
         For i = 1 To mCArray_Pay.ItemCount
            strDetail = "|" & mCArray_Pay(i, COL_PAY.C_BUDGET_DESC) & "|" & mCArray_Pay(i, COL_PAY.C_REQ_AMT)
            
            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
            
            dblPayAmt = dblPayAmt + CDbl(Unformat_Money(mCArray_Pay(i, COL_PAY.C_REQ_AMT)))
         Next i
         Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 3)
         
         DETAIL_FORMAT = "<85|>15;"
         strDetail = "รวมรายจ่าย|" & Format_Money(str(dblPayAmt))
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
         
         .FreeLine
         Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 2)
         
         dblBalanceAmt = CDbl(Unformat_Money(mRemainAmt)) + dbltotRevAmt - dblPayAmt
         strDetail = "เงินคงเหลือ ณ วันที่ " & _
                              Mid$(GetLastDateOfMonth(mParam("BUDGET_MONTH"), mParam("BUDGET_YEAR")), 9, 2) & " " & _
                              LongMonthTH(mParam("BUDGET_MONTH")) & " "
      
         If val(mParam("BUDGET_MONTH")) >= 10 Then
            strDetail = strDetail & val(mParam("BUDGET_YEAR")) - 1
         Else
            strDetail = strDetail & mParam("BUDGET_YEAR")
         End If
         
         strDetail = strDetail & "|" & Format_Money(str(dblBalanceAmt))
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
         Call DrawUnderline(mvsp, "D", DETAIL_FORMAT, 2)
         
         
         isLastPage = True
         
      .EndDoc
      
      End With

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function


