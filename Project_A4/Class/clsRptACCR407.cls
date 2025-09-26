VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR407"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR407"
Private Const SCREEN_ID = "ACCR407"
Private Const TITLE_NAME = "รายงานครุภัณฑ์อุปกรณ์สำนักงาน เพิ่ม/ลด ระหว่างปี"
Private Const C_ORIENTATION = orPortrait

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String

Private mCArray As CgrdArray
Private mCArray2 As CgrdArray
Private mCArray3 As CgrdArray
Private mExcel As Object
Private WithEvents mVsp As SVSP
Attribute mVsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Dim stmp As String
Private sFirst_date As String
Private sLast_date As String

Private blnLastRecord As Boolean

Dim check As Double
Dim rowCount As Long
Dim tmpi As Long
Dim tmphead As String

'เก็บผลรวมตามประเภทครุภัณฑ์
Dim mOldOffEqType As String
Dim mTotCost As Double
Dim mTotDeprec As Double
Dim mTotDisposalCost As Double
Dim mTotCostEQDisp As Double

'เก็บผลรวมทั้งหมด
Dim mSumCost As Double
Dim mSumDeprec As Double
Dim mSumDisposalCost As Double
Dim mSumCostEQDisp As Double

Private Enum COL
   C_OFF_EQ_TYPE_CODE
   C_OFF_EQ_NO
   C_OFF_EQ_USEFULE_LIFE
   C_RECEIVE_DATE
   C_COST
   C_SUM_DEPREC
   C_DISPOSAL_DATE
   C_DISPOSAL_COST
   C_COST_EQ_DISP
   C_PAY_DOC_NO
   count
End Enum

Private Enum COL_DET
   C_OFF_EQ_TYPE_CODE
   C_SUM_BALANCE
   C_SUM_COUNT
   C_SUM_RECEIVE
   C_SUM_DISPOSAL
   count
End Enum

Private Enum COL_BOT
   C_OFF_EQ_TYPE_CODE
   C_SUM_COUNT
   C_SUM_COST
   C_SUM_DISPOSAL
   C_SUM_TOTAL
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
   Set mCArray2 = Nothing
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
   Set mVsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle

'   Set mcgrdArray = New CgrdArray
       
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
Dim strTmp As String
Dim pSASD As Long
Dim rcode As Long
Dim rcode2 As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim rowCount As Long
Dim Rowcount2 As Long

GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.init(COL.count)
   Set mCArray2 = New CgrdArray
   Call mCArray2.init(COL_DET.count)
   
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_FR", mParam("MONTH_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_TO", mParam("MONTH_TO")) Then GoTo BEFORE_EXIT
   If mParam("OFF_EQ_TYPE_NAME") <> "ทั้งหมด" Then
      If Not SASDAddVar(gSaSc, pSASD, "TYPE_ID", mParam("OFF_EQ_TYPE_ID")) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "DATA_GROUP", mParam("DATA_GROUP")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A4_RepACCR407", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   


'   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Rowcount2 = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_2"))
   sFirst_date = ThaiShortDate2(SASDGetValue(gSaSc, rcode, "FIRST_DATE"))
   sLast_date = ThaiShortDate2(SASDGetValue(gSaSc, rcode, "LAST_DATE"))

   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
   Call cls.SetValue(COL.C_OFF_EQ_NO, "OFF_EQ_NO")
   Call cls.SetValue(COL.C_OFF_EQ_USEFULE_LIFE, "OFF_EQ_USEFUL_LIFE")
   Call cls.SetValue(COL.C_RECEIVE_DATE, "RECEIVE_DATE")
   Call cls.SetValue(COL.C_COST, "COST")
   Call cls.SetValue(COL.C_SUM_DEPREC, "SUM_DEPREC")
   Call cls.SetValue(COL.C_DISPOSAL_DATE, "DISPOSAL_DATE")
   Call cls.SetValue(COL.C_DISPOSAL_COST, "DISPOSAL_COST")
   Call cls.SetValue(COL.C_COST_EQ_DISP, "COST_EQ_DISP")
   Call cls.SetValue(COL.C_PAY_DOC_NO, "PAY_DOC_NO")

   Set cls2 = New clsPipeData
   Call cls2.init(gSaSc, columnpipe, Rowcount2, COL_DET.count, rcode)
   Call cls2.SetValue(COL_DET.C_OFF_EQ_TYPE_CODE, "SUM_OFF_EQ_TYPE_CODE")
   Call cls2.SetValue(COL_DET.C_SUM_BALANCE, "SUM_BALANCE")
   Call cls2.SetValue(COL_DET.C_SUM_RECEIVE, "SUM_RECEIVE_CNT")
   Call cls2.SetValue(COL_DET.C_SUM_DISPOSAL, "SUM_DISPOSAL_CNT")
   Call cls2.SetValue(COL_DET.C_SUM_COUNT, "SUM_COUNT")

'    'Output
   mSumCost = 0
   mSumDeprec = 0
   mSumDisposalCost = 0
   mSumCostEQDisp = 0
   For i = 0 To rowCount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.C_OFF_EQ_TYPE_CODE) = cls.GetValue(COL.C_OFF_EQ_TYPE_CODE)
      pData(COL.C_OFF_EQ_NO) = cls.GetValue(COL.C_OFF_EQ_NO)
      pData(COL.C_OFF_EQ_USEFULE_LIFE) = cls.GetValue(COL.C_OFF_EQ_USEFULE_LIFE)
      
      strTmp = cls.GetValue(COL.C_COST)
      mSumCost = mSumCost + val(strTmp)
      pData(COL.C_COST) = Format_Money2(strTmp)
      
      strTmp = cls.GetValue(COL.C_SUM_DEPREC)
      mSumDeprec = mSumDeprec + val(strTmp)
      pData(COL.C_SUM_DEPREC) = Format_Money2(strTmp)
      
      
'      pData(COL.C_DISPOSAL_COST) = Format_Money2(cls.GetValue(COL.C_DISPOSAL_COST))
      strTmp = cls.GetValue(COL.C_DISPOSAL_COST)
      mSumDisposalCost = mSumDisposalCost + val(strTmp)
      pData(COL.C_DISPOSAL_COST) = Format_Money2(strTmp)
'      pData(COL.C_COST_EQ_DISP) = Format_Money2(cls.GetValue(COL.C_COST_EQ_DISP))
      strTmp = cls.GetValue(COL.C_COST_EQ_DISP)
      mSumCostEQDisp = mSumCostEQDisp + val(strTmp)
      pData(COL.C_COST_EQ_DISP) = Format_Money2(strTmp)
      
      pData(COL.C_RECEIVE_DATE) = ThaiShortDate2(cls.GetValue(COL.C_RECEIVE_DATE))
      pData(COL.C_DISPOSAL_DATE) = ThaiShortDate2(cls.GetValue(COL.C_DISPOSAL_DATE))
      pData(COL.C_PAY_DOC_NO) = cls.GetValue(COL.C_PAY_DOC_NO)
      mCArray.Add pData
   Next i

   For i = 0 To Rowcount2 - 1
      ReDim pData(COL_DET.count) As String
      ReDim pData(0 To COL_DET.count) As String
      pData(COL_DET.C_OFF_EQ_TYPE_CODE) = cls2.GetValue(COL_DET.C_OFF_EQ_TYPE_CODE)
      'pData(COL_DET.C_SUM_COUNT) = cls2.GetValue(COL_DET.C_SUM_COUNT)
      pData(COL_DET.C_SUM_BALANCE) = cls2.GetValue(COL_DET.C_SUM_BALANCE)
      pData(COL_DET.C_SUM_RECEIVE) = cls2.GetValue(COL_DET.C_SUM_RECEIVE)
      pData(COL_DET.C_SUM_DISPOSAL) = cls2.GetValue(COL_DET.C_SUM_DISPOSAL)
      pData(COL_DET.C_SUM_COUNT) = cls2.GetValue(COL_DET.C_SUM_COUNT)
      mCArray2.Add pData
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
Dim strPrint As String
Dim pCol() As Long
Dim tmpDate As String
Dim strDate As String
Dim oldReqname As String
Dim count As Long
Dim Tsum As Double
Dim sum1 As Double
Dim sum2 As Double
Dim sum3 As Double
Dim tmp_Dsum As String
Dim tmp_Tsum As String
Dim sCode As String
Dim count2 As Double
Dim sumbot As Double
Dim pData() As String
Dim sTypeCode As String

Dim sumFormat As String
Dim TOT_DETAIL_FORMAT As String
Dim dHight As Double


      C_HEAD_FILE_FORMAT = "^100|;"
      COLUMN_FORMAT = "^5|^5|^11|^5|^8|^10|^10|^8|^9|^9|^13;"
      DETAIL_FORMAT = "^5|^5|^11|^5|^8|>10|>10|^8|>9|>9|<13;"
      TOT_DETAIL_FORMAT = "^0|^0|^0|^0|>34|>10|>10|^8|>9|>9|<13;"
      
      sumFormat = ">5|>5|>11|>5|>8|>10|>10|>8|>9|>9|13;"

     With mVsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mVsp.PageWidth
      m_LWidth = m_PWidth - mVsp.MarginLeft - mVsp.MarginRight
      
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         count = 0

         
         
         .TableBorder = tbAll


'         If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
         Set mCArray3 = New CgrdArray
         Call mCArray3.init(COL_BOT.count)

         .FontBold = False

'      =======================================
            blnLastRecord = False
            
            mTotCost = 0
            mTotDeprec = 0
            mTotDisposalCost = 0
            mTotCostEQDisp = 0
            mOldOffEqType = mCArray(1, COL.C_OFF_EQ_TYPE_CODE)
            
            For i = 1 To mCArray.ItemCount
                    If mCArray(i, COL.C_OFF_EQ_TYPE_CODE) = mCArray(i - 1, COL.C_OFF_EQ_TYPE_CODE) Then
                       sCode = ""
                    Else
                       If i <> 1 Or i = mCArray.ItemCount Then
                             ReDim pData(COL_BOT.count) As String
                             ReDim pData(0 To COL_BOT.count) As String
                             For j = 1 To mCArray2.ItemCount
                                      If mCArray2(j, COL_DET.C_OFF_EQ_TYPE_CODE) = sTypeCode Then
                                      sum1 = mCArray2(j, COL_DET.C_SUM_COUNT)
                                      End If
                             Next j
                             pData(COL_BOT.C_OFF_EQ_TYPE_CODE) = sTypeCode
                             pData(COL_BOT.C_SUM_COUNT) = sum1
                             pData(COL_BOT.C_SUM_COST) = count
                             pData(COL_BOT.C_SUM_DISPOSAL) = count2
                             pData(COL_BOT.C_SUM_TOTAL) = sum1 + count - count2
                             mCArray3.Add pData
                    End If
                       sCode = mCArray(i, COL.C_OFF_EQ_TYPE_CODE)
                       count = 0
                       count2 = 0
                       sTypeCode = mCArray(i, COL.C_OFF_EQ_TYPE_CODE)
                    End If
                    
                    '  เก็บผลรวมตามประเภทครุภัณฑ์
                    If mCArray(i, COL.C_OFF_EQ_TYPE_CODE) = mOldOffEqType Then
                        mTotCost = mTotCost + CDbl(Unformat_Money(mCArray(i, COL.C_COST)))
                        mTotDeprec = mTotDeprec + CDbl(Unformat_Money(mCArray(i, COL.C_SUM_DEPREC)))
                        mTotDisposalCost = mTotDisposalCost + CDbl(Unformat_Money(mCArray(i, COL.C_DISPOSAL_COST)))
                        mTotCostEQDisp = mTotCostEQDisp + CDbl(Unformat_Money(mCArray(i, COL.C_COST_EQ_DISP)))
                    Else
                        'แสดงผลรวมตามประเภทครุภัณฑ์
                        strPrint = "||||รวมรหัส " & mOldOffEqType & "|" & Format_Money(CStr(mTotCost)) & "|" & Format_Money(CStr(mTotDeprec)) & "||" & Format_Money(CStr(mTotDisposalCost)) & "|" & Format_Money(CStr(mTotCostEQDisp)) & "|;"

                        If .currentY + .TextHei > .PageHeightBeforeNewPage Then Call .NewPage
                        .StartTable
                            Call .AddTable_MAdj(TOT_DETAIL_FORMAT, strPrint, pCol, "")
                            Call .TableCell(True, tcFontBold, 1, 11)
                            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 11)
                        .EndTable
                       
                        'เก็บค่ารายการปัจจุบัน
                        mTotCost = CDbl(Unformat_Money(mCArray(i, COL.C_COST)))
                        mTotDeprec = CDbl(Unformat_Money(mCArray(i, COL.C_SUM_DEPREC)))
                        mTotDisposalCost = CDbl(Unformat_Money(mCArray(i, COL.C_DISPOSAL_COST)))
                        mTotCostEQDisp = CDbl(Unformat_Money(mCArray(i, COL.C_COST_EQ_DISP)))
                        
                    End If

                    If mCArray(i, COL.C_RECEIVE_DATE) <> "" Then
                       count = count + 1
                    End If
                    If mCArray(i, COL.C_DISPOSAL_DATE) <> "" Then
                       count2 = count2 + 1
                    End If

                    strPrint = i & "|" & sCode & "|" & _
                                   mCArray(i, COL.C_OFF_EQ_NO) & "|" & mCArray(i, COL.C_OFF_EQ_USEFULE_LIFE) & "|" & _
                                   mCArray(i, COL.C_RECEIVE_DATE) & "|" & mCArray(i, COL.C_COST) & "|" & mCArray(i, COL.C_SUM_DEPREC) & "|" & _
                                   mCArray(i, COL.C_DISPOSAL_DATE) & "|" & mCArray(i, COL.C_DISPOSAL_COST) & "|" & mCArray(i, COL.C_COST_EQ_DISP) & "|" & _
                                   mCArray(i, COL.C_PAY_DOC_NO) & "|;"
        
                    If (i = mCArray.ItemCount) Then
                       dHight = 0
                       Call CalTable(mVsp, pCol, DETAIL_FORMAT, strPrint, dHight)
                       Call CalTable(mVsp, pCol, sumFormat, "||||รวมทั้งสิ้น|" & Format_Money(CStr(mSumCost)) & "|" & Format_Money(CStr(mSumDeprec)) & "||" & Format_Money(CStr(mSumDisposalCost)) & "|" & Format_Money(CStr(mSumCostEQDisp)) & "|;", dHight)
                       
                       If ((.currentY + dHight) > .PageHeightBeforeNewPage) Then
                          .NewPage
                       End If
                    End If
        
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    check = i
                    mOldOffEqType = mCArray(i, COL.C_OFF_EQ_TYPE_CODE)
                    
          Next i

         'แสดงผลรวมตามประเภทครุภัณฑ์
         strPrint = "||||รวมรหัส " & mOldOffEqType & "|" & Format_Money(CStr(mTotCost)) & "|" & Format_Money(CStr(mTotDeprec)) & "||" & Format_Money(CStr(mTotDisposalCost)) & "|" & Format_Money(CStr(mTotCostEQDisp)) & "|;"
        
         .StartTable
             Call .AddTable_MAdj(TOT_DETAIL_FORMAT, strPrint, pCol, "")
             Call .TableCell(True, tcFontBold, 1, 11)
             Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 11)
         .EndTable
                        
         .TableBorder = tbNone
         dHight = .currentY
         .StartTable
            strPrint = "||||รวมทั้งสิ้น|" & Format_Money(CStr(mSumCost)) & "|" & Format_Money(CStr(mSumDeprec)) & "||" & Format_Money(CStr(mSumDisposalCost)) & "|" & Format_Money(CStr(mSumCostEQDisp)) & "|;"
            Call .AddTable_MAdj(sumFormat, strPrint, pCol(), "")
            Call .TableCell(4, tcColSpan, 1, 1, 1, 4)
         .EndTable
         Call DrawLineHorizonSpecial(mVsp, pCol, sumFormat, 6, 10)
         Call DrawLineVerticalSpecial(mVsp, pCol, sumFormat, 6, dHight, .currentY)
         Call DrawLineVerticalSpecial(mVsp, pCol, sumFormat, 7, dHight, .currentY)
         Call DrawLineVerticalSpecial(mVsp, pCol, sumFormat, 8, dHight, .currentY)
         Call DrawLineVerticalSpecial(mVsp, pCol, sumFormat, 9, dHight, .currentY)
         Call DrawLineVerticalSpecial(mVsp, pCol, sumFormat, 10, dHight, .currentY)
         Call DrawLineVerticalSpecial(mVsp, pCol, sumFormat, 11, dHight, .currentY)

         ReDim pData(COL_BOT.count) As String
         ReDim pData(0 To COL_BOT.count) As String
'         For j = 1 To mCArray2.ItemCount
'                  If mCArray2(j, COL_DET.C_OFF_EQ_TYPE_CODE) = sTypecode Then
'                  sum1 = mCArray2(j, COL_DET.C_SUM_COUNT)
'                  End If
'         Next j
'                     pData(COL_BOT.C_OFF_EQ_TYPE_CODE) = sTypecode
'                     pData(COL_BOT.C_SUM_COUNT) = sum1
'                     pData(COL_BOT.C_SUM_COST) = count
'                     pData(COL_BOT.C_SUM_DISPOSAL) = count2
'                     pData(COL_BOT.C_SUM_TOTAL) = sum1 + count - count2
'                     mCArray3.Add pData

'==========================================================
         Call .FreeLine
         .TableBorder = tbNone
         For i = 1 To mCArray2.ItemCount
                strPrint = "รหัส" & "|" & mCArray2(i, COL_DET.C_OFF_EQ_TYPE_CODE) & "|" & _
                "ทั้งหมด" & "|" & mCArray2(i, COL_DET.C_SUM_BALANCE) & "|" & "เพิ่ม" & "|" & _
                mCArray2(i, COL_DET.C_SUM_RECEIVE) & "|" & "ลด" & "|" & mCArray2(i, COL_DET.C_SUM_DISPOSAL) & "|" & _
                "คงเหลือ" & "|" & mCArray2(i, COL_DET.C_SUM_COUNT) & "|" & "หน่วย" & "|;"
                Call .AddTable_MAdj("^7|^6|^8|<8|<6|<6|<6|<6|<8|<6|<25;", strPrint, pCol(), "")
         Next i

     
         blnLastRecord = True
      .EndDoc
      Call PrintOverlayPageNo(mVsp)
      
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub


Private Sub mvsp_EndPage()
On Error GoTo ErrHandle
   
   mVsp.CancelPrintFile = mVsp.SaveFile And Not blnLastRecord
   
   Call PrintFooterGlobal(mVsp, SCREEN_ID)
   
   mVsp.CancelPrintFile = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_EndPage", gErrhandler.LastErrMsg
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
   Dim pCol() As Long
   Dim strFormat As String
   
   Dim blnHaveData As Boolean
   
   With mVsp
   
      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP


      Call .AddTable("^100|;", "", "รายงานครุภัณฑ์อุปกรณ์สำนักงาน เพิ่ม/ลด ระหว่างปี|;", pCol())
      strTmp = "|ปีงบประมาณ " & mParam("BUDGET_YEAR")
      If mParam("MONTH_FROM") <> "" Then
         strTmp = strTmp & " เดือน " & LongMonthTH(mParam("MONTH_FROM"))
         If mParam("MONTH_TO") <> mParam("MONTH_FROM") Then
            strTmp = strTmp & " - " & LongMonthTH(mParam("MONTH_TO"))
         End If
      End If
         
      .StartTable
         Call .AddTable("^25|^50|>25|;", "", strTmp & "|วันที่พิมพ์ " & GetServerUserDate(True) & ";", pCol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable

      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      blnHaveData = False
      strTmp = "เงื่อนไข : " 'ปีงบประมาณ " & mParam("BUDGET_YEAR")
'            If mParam("MONTH_FROM") <> "" Then
'               strTmp = strTmp & "เดือน " & LongMonthTH(mParam("MONTH_FROM")) & IIf(mParam("MONTH_TO") <> mParam("MONTH_FROM"), "-" & LongMonthTH(mParam("MONTH_TO")), "")
'               blnHaveData = True
'            End If
            
            If mParam("OFF_EQ_TYPE_NAME") <> "" Then
               'strTmp = strTmp & IIf(blnHaveData, ", ", "")
               strTmp = strTmp & "รหัสอ้างอิงประเภทเครื่องใช้สำนักงาน " & mParam("OFF_EQ_TYPE_NAME")
               blnHaveData = True
            End If
            
            If mParam("DATA_GROUP") <> "" Then
                strTmp = strTmp & IIf(blnHaveData, ", ", "") & "ประเภท "
                Select Case mParam("DATA_GROUP")
                Case "A"
                    strTmp = strTmp & "ทั้งหมด"
                Case "I"
                    strTmp = strTmp & "เพิ่ม"
                Case "D"
                    strTmp = strTmp & "ลด"
                End Select
            End If
            
            strTmp = strTmp & "|;"

      Call .AddTable("<100|;", "", strTmp, pCol())
      If check <> mCArray.ItemCount Or mCArray.ItemCount = 0 Then
         Call PrintHeader
      End If
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
      .CancelPrintFile = False
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle


Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim strPrint  As String
Dim sTableHead As String

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mVsp
   .Orientation = C_ORIENTATION
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   mVsp.FontName = G_FONTNAMEHEADER
   mVsp.FontSize = G_FONTSIZEHEADER
   mVsp.FontBold = True
   tbdTemp = mVsp.TableBorder
   mVsp.TableBorder = tbAll
   
   .FontBold = True
   strPrint = "ลำดับที่|รหัส|หมายเลข" & vbCrLf & "ครุภัณฑ์|อายุ" & vbCrLf & "การใช้" & vbCrLf & "งาน|วันที่ได้มา|ราคาได้มา|ค่าเสื่อมสะสม|วันที่จำหน่าย|ราคา" & vbCrLf & "จำหน่าย|ราคาได้มา" & vbCrLf & "(สินทรัพย์" & vbCrLf & "จำหน่าย)|เลขที่ใบเสร็จรับเงิน"
   Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
   
   End With

   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub








