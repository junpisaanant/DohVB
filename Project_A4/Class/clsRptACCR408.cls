VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR408"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR408"
Private Const SCREEN_ID = "ACCR408"
Private Const TITLE_NAME = "รายงานครุภัณฑ์อาคารสถานที่ เพิ่ม/ลด ระหว่างปี"
Private Const C_ORIENTATION = orPortrait

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String

Private mCArray As CgrdArray
Private mCArray2 As CgrdArray
Private mCArray3 As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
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

Dim mSumCost As Double
Dim mSumDeprec As Double
Dim mDisCost As Double
Dim mCostEqDisp As Double

Private Const C_BUILD_TYPE_BUILDING As String = "B"
Private Const C_BUILD_TYPE_EXTENDED  As String = "X"
Private Const C_BUILD_TYPE_EXTENDED_DESC As String = "ต่อเติม"

Private Enum COL
   C_BUILD_TYPE
   C_BUILD_TYPE_NAME
   C_BUILD_NO
   C_BUILD_NAME
   C_BUILD_USEFULE_LIFE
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
   C_BUILD_TYPE_NAME
   C_SUM_BALANCE
   C_SUM_COUNT
   C_SUM_RECEIVE
   C_SUM_DISPOSAL
   count
End Enum

Private Enum COL_BOT
   C_BUILD_TYPE_NAME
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

'   Set mcgrdArray = New CgrdArray
       
      Call GetData(errcode)
         If errcode = RET_OK Or errcode = RET_DATA_NOT_FOUND Then
            Call PrintDetail
            Previews = True
         End If
   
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

Private Function GetData(errcode As Long) As Boolean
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
Dim rowCount2 As Long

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
   If Not SASDAddVar(gSaSc, pSASD, "TYPE_ID", mParam("BUILD_TYPE_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATA_GROUP", mParam("DATA_GROUP")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A4_RepACCR408", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
'   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   rowCount2 = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_2"))
   sFirst_date = ThaiShortDate2(SASDGetValue(gSaSc, rcode, "FIRST_DATE"))
   sLast_date = ThaiShortDate2(SASDGetValue(gSaSc, rcode, "LAST_DATE"))

   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.C_BUILD_TYPE, "PRODUCT_TYPE")
   Call cls.SetValue(COL.C_BUILD_TYPE_NAME, "BUILD_TYPE_NAME")
   Call cls.SetValue(COL.C_BUILD_NO, "BUILD_NO")
   Call cls.SetValue(COL.C_BUILD_NAME, "BUILD_NAME")
   Call cls.SetValue(COL.C_BUILD_USEFULE_LIFE, "BUILD_USEFUL_LIFE")
   Call cls.SetValue(COL.C_RECEIVE_DATE, "RECEIVE_DATE")
   Call cls.SetValue(COL.C_COST, "COST_AMT")
   Call cls.SetValue(COL.C_SUM_DEPREC, "SUM_DEPREC")
   Call cls.SetValue(COL.C_DISPOSAL_DATE, "DISPOSAL_DATE")
   Call cls.SetValue(COL.C_DISPOSAL_COST, "DISPOSAL_COST")
   Call cls.SetValue(COL.C_COST_EQ_DISP, "COST_EQ_DISP")
   Call cls.SetValue(COL.C_PAY_DOC_NO, "PAY_DOC_NO")

   Set cls2 = New clsPipeData
   Call cls2.init(gSaSc, ColumnPipe, rowCount2, COL_DET.count, rcode)
   Call cls2.SetValue(COL_DET.C_BUILD_TYPE_NAME, "SUM_BUILD_TYPE_NAME")
   Call cls2.SetValue(COL_DET.C_SUM_BALANCE, "SUM_BALANCE")
   Call cls2.SetValue(COL_DET.C_SUM_RECEIVE, "SUM_RECEIVE_CNT")
   Call cls2.SetValue(COL_DET.C_SUM_DISPOSAL, "SUM_DISPOSAL_CNT")
   Call cls2.SetValue(COL_DET.C_SUM_COUNT, "SUM_COUNT")

'    'Output
   mSumCost = 0
   mSumDeprec = 0
   For i = 0 To rowCount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.C_BUILD_TYPE) = cls.GetValue(COL.C_BUILD_TYPE)
      pData(COL.C_BUILD_TYPE_NAME) = cls.GetValue(COL.C_BUILD_TYPE_NAME)
      pData(COL.C_BUILD_NO) = cls.GetValue(COL.C_BUILD_NO)
      pData(COL.C_BUILD_NAME) = cls.GetValue(COL.C_BUILD_NAME)
      pData(COL.C_BUILD_USEFULE_LIFE) = cls.GetValue(COL.C_BUILD_USEFULE_LIFE)
      
      strTmp = cls.GetValue(COL.C_COST)
      mSumCost = mSumCost + val(strTmp)
      pData(COL.C_COST) = Format_Money2(strTmp)
      
      strTmp = cls.GetValue(COL.C_SUM_DEPREC)
      mSumDeprec = mSumDeprec + val(strTmp)
      pData(COL.C_SUM_DEPREC) = Format_Money2(strTmp)
      
      strTmp = cls.GetValue(COL.C_DISPOSAL_COST)
      mDisCost = mDisCost + val(strTmp)
      pData(COL.C_DISPOSAL_COST) = Format_Money2(strTmp)
      
      strTmp = cls.GetValue(COL.C_COST_EQ_DISP)
      mCostEqDisp = mCostEqDisp + val(strTmp)
      pData(COL.C_COST_EQ_DISP) = Format_Money2(strTmp)
      
      pData(COL.C_RECEIVE_DATE) = ThaiShortDate2(cls.GetValue(COL.C_RECEIVE_DATE))
      pData(COL.C_DISPOSAL_DATE) = ThaiShortDate2(cls.GetValue(COL.C_DISPOSAL_DATE))
      pData(COL.C_PAY_DOC_NO) = cls.GetValue(COL.C_PAY_DOC_NO)
      mCArray.Add pData
   Next i

   For i = 0 To rowCount2 - 1
      ReDim pData(COL_DET.count) As String
      ReDim pData(0 To COL_DET.count) As String
      pData(COL_DET.C_BUILD_TYPE_NAME) = cls2.GetValue(COL_DET.C_BUILD_TYPE_NAME)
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
Dim strprint As String
Dim pcol() As Long
Dim tmpDate As String
Dim strDate As String
Dim oldReqname As String
Dim orderNo As Long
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
Dim sBuildNo As String

Dim sumFormat As String
Dim dHight As Double

      C_HEAD_FILE_FORMAT = "^100|;"
      COLUMN_FORMAT = "^5|^6|^11|^6|^8|^10|^10|^9|^7|^9|^12;"
      DETAIL_FORMAT = "^5|^6|^11|^6|^8|>10|>10|^9|>7|>9|<12;"
      
      sumFormat = ">5|>6|>11|>6|>8|>10|>10|>9|>7|>9|<12;"

     With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL - 1
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         orderNo = 0
         count = 0
         
         .TableBorder = tbAll

         Set mCArray3 = New CgrdArray
         Call mCArray3.init(COL_BOT.count)

         .FontBold = False

'      =======================================
            blnLastRecord = False
            For i = 1 To mCArray.ItemCount
               If mCArray(i, COL.C_BUILD_TYPE) = C_BUILD_TYPE_BUILDING Then
                  orderNo = orderNo + 1
               End If
               
               If mCArray(i, COL.C_BUILD_TYPE_NAME) = mCArray(i - 1, COL.C_BUILD_TYPE_NAME) Then
                  sCode = ""
               Else
                  If i <> 1 Or i = mCArray.ItemCount Then
                        ReDim pData(COL_BOT.count) As String
                        ReDim pData(0 To COL_BOT.count) As String
                        For j = 1 To mCArray2.ItemCount
                                 If mCArray2(j, COL_DET.C_BUILD_TYPE_NAME) = sTypeCode Then
                                 sum1 = mCArray2(j, COL_DET.C_SUM_COUNT)
                                 End If
                        Next j
                        pData(COL_BOT.C_BUILD_TYPE_NAME) = sTypeCode
                        pData(COL_BOT.C_SUM_COUNT) = sum1
                        pData(COL_BOT.C_SUM_COST) = count
                        pData(COL_BOT.C_SUM_DISPOSAL) = count2
                        pData(COL_BOT.C_SUM_TOTAL) = sum1 + count - count2
                        mCArray3.Add pData
                  End If
                  sCode = mCArray(i, COL.C_BUILD_TYPE_NAME)
                  count = 0
                  count2 = 0
                  sTypeCode = mCArray(i, COL.C_BUILD_TYPE_NAME)
               End If
   
   
'               If mCArray(i, COL.C_BUILD_TYPE_NAME) = mCArray(i - 1, COL.C_BUILD_TYPE_NAME) Then
'                  sCode = ""
'               Else
'                  sCode = mCArray(i, COL.C_BUILD_TYPE_NAME)
'                  sTypeCode = mCArray(i, COL.C_BUILD_TYPE_NAME)
'                  count = 0
'                  count2 = 0
'               End If
'
'               If i <> 1 Or i = mCArray.ItemCount Then
'                     ReDim pData(COL_BOT.count) As String
'                     ReDim pData(0 To COL_BOT.count) As String
'                     For j = 1 To mCArray2.ItemCount
'                        If mCArray2(j, COL_DET.C_BUILD_TYPE_NAME) = sTypeCode Then
'                           sum1 = mCArray2(j, COL_DET.C_SUM_COUNT)
'                        End If
'                     Next j
'                     pData(COL_BOT.C_BUILD_TYPE_NAME) = sTypeCode
'                     pData(COL_BOT.C_SUM_COUNT) = sum1
'                     pData(COL_BOT.C_SUM_COST) = count
'                     pData(COL_BOT.C_SUM_DISPOSAL) = count2
'                     pData(COL_BOT.C_SUM_TOTAL) = sum1 + count - count2
'                     mCArray3.Add pData
'               End If
                              
               If mCArray(i, COL.C_RECEIVE_DATE) <> "" Then
                  count = count + 1
               End If
               If mCArray(i, COL.C_DISPOSAL_DATE) <> "" Then
                  count2 = count2 + 1
               End If
               
'               strprint = IIf((mCArray(i, COL.C_BUILD_TYPE) = C_BUILD_TYPE_BUILDING), orderNo, "") & "|" & sCode & "|" & _
'                              mCArray(i, COL.C_BUILD_NAME) & "|" & _
'                              mCArray(i, COL.C_BUILD_USEFULE_LIFE) & "|" & _
'                              mCArray(i, COL.C_RECEIVE_DATE) & "|" & mCArray(i, COL.C_COST) & "|" & mCArray(i, COL.C_SUM_DEPREC) & "|" & _
'                              mCArray(i, COL.C_DISPOSAL_DATE) & "|" & mCArray(i, COL.C_DISPOSAL_COST) & "|" & mCArray(i, COL.C_COST_EQ_DISP) & "|" & _
'                              mCArray(i, COL.C_PAY_DOC_NO) & "|;"
               
               sBuildNo = IIf(mCArray(i, COL.C_BUILD_TYPE) = C_BUILD_TYPE_EXTENDED, C_BUILD_TYPE_EXTENDED_DESC & " " & mCArray(i, COL.C_BUILD_NO), mCArray(i, COL.C_BUILD_NO))
               
               strprint = IIf((mCArray(i, COL.C_BUILD_TYPE) = C_BUILD_TYPE_BUILDING), orderNo, "") & "|" & sCode & "|" & _
                              sBuildNo & "|" & _
                              mCArray(i, COL.C_BUILD_USEFULE_LIFE) & "|" & _
                              mCArray(i, COL.C_RECEIVE_DATE) & "|" & mCArray(i, COL.C_COST) & "|" & mCArray(i, COL.C_SUM_DEPREC) & "|" & _
                              mCArray(i, COL.C_DISPOSAL_DATE) & "|" & mCArray(i, COL.C_DISPOSAL_COST) & "|" & mCArray(i, COL.C_COST_EQ_DISP) & "|" & _
                              mCArray(i, COL.C_PAY_DOC_NO) & "|;"
               
               Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "0|0.82|0.84|0|0|0|0|0|0|0|0")
               
               If (i = mCArray.ItemCount) Then
                  dHight = 0
                  strprint = "||||รวม|" & Format_Money(CStr(mSumCost)) & "|" & Format_Money(CStr(mSumDeprec)) & "||" & Format_Money(CStr(mDisCost)) & "|" & Format_Money(CStr(mCostEqDisp)) & "||;"
                              
                  Call CalTable(mvsp, pcol, DETAIL_FORMAT, strprint, dHight)
                  Call CalTable(mvsp, pcol, sumFormat, strprint, dHight)
                  
                  If ((.currentY + dHight) > .PageHeightBeforeNewPage) Then
                     .NewPage
                  End If
                  Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "0|0.82|0.84|0|0|0|0|0|0|0|0")
               End If
   
               
               check = i

          Next i

         .TableBorder = tbNone
         dHight = .currentY
         .StartTable
            strprint = "||||รวม|" & Format_Money(CStr(mSumCost)) & "|" & Format_Money(CStr(mSumDeprec)) & "||" & Format_Money(CStr(mDisCost)) & "|" & Format_Money(CStr(mCostEqDisp)) & "||;"
            Call .AddTable_MAdj(sumFormat, strprint, pcol(), "")
            Call .TableCell(4, tcColSpan, 1, 1, 1, 4)
         .EndTable
         Call DrawLineHorizonSpecial(mvsp, pcol, sumFormat, 6, 10)
         Call DrawLineVerticalSpecial(mvsp, pcol, sumFormat, 6, dHight, .currentY)
         Call DrawLineVerticalSpecial(mvsp, pcol, sumFormat, 7, dHight, .currentY)
         Call DrawLineVerticalSpecial(mvsp, pcol, sumFormat, 8, dHight, .currentY)
         Call DrawLineVerticalSpecial(mvsp, pcol, sumFormat, 9, dHight, .currentY)
         Call DrawLineVerticalSpecial(mvsp, pcol, sumFormat, 10, dHight, .currentY)
         Call DrawLineVerticalSpecial(mvsp, pcol, sumFormat, 11, dHight, .currentY)

        ReDim pData(COL_BOT.count) As String
        ReDim pData(0 To COL_BOT.count) As String

'==========================================================
         .FreeLine
         .TableBorder = tbNone
         For i = 1 To mCArray2.ItemCount
         strprint = "ประเภท" & "|" & mCArray2(i, COL_DET.C_BUILD_TYPE_NAME) & "|" & _
         "ทั้งหมด" & "|" & mCArray2(i, COL_DET.C_SUM_BALANCE) & "|" & "เพิ่ม" & "|" & _
         mCArray2(i, COL_DET.C_SUM_RECEIVE) & "|" & "ลด" & "|" & mCArray2(i, COL_DET.C_SUM_DISPOSAL) & "|" & _
         "คงเหลือ" & "|" & mCArray2(i, COL_DET.C_SUM_COUNT) & "|" & "อาคาร" & "|;"
         Call .AddTable_MAdj("^7|<20|<7|<8|<5|<5|<5|<5|<8|<6|<21;", strprint, pcol(), "0|0.90|0|0|0|0|0|0|0|0|0")
         Next i

         blnLastRecord = True
      .EndDoc
      Call PrintOverlayPageNo(mvsp)
      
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
   
   mvsp.CancelPrintFile = mvsp.SaveFile And Not blnLastRecord
   
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
   
   mvsp.CancelPrintFile = False
   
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
   Dim pcol() As Long
   Dim strFormat As String
   
   Dim blnHaveData As Boolean
   
   With mvsp
   
      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP


      Call .AddTable("^100|;", "", "รายงานครุภัณฑ์อาคารสถานที่ เพิ่ม/ลด ระหว่างปี|;", pcol())
      strTmp = "|ปีงบประมาณ " & mParam("BUDGET_YEAR")
      If mParam("MONTH_FROM") <> "" Then
         strTmp = strTmp & " เดือน " & LongMonthTH(mParam("MONTH_FROM"))
         If mParam("MONTH_TO") <> mParam("MONTH_FROM") Then
            strTmp = strTmp & " - " & LongMonthTH(mParam("MONTH_TO"))
         End If
      End If
         
      .StartTable
         Call .AddTable("^25|^50|>25|;", "", strTmp & "|วันที่พิมพ์ " & GetServerUserDate(True) & ";", pcol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable

      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      blnHaveData = False
      strTmp = "เงื่อนไข : " 'ปีงบประมาณ " & mParam("BUDGET_YEAR")
'            If mParam("MONTH_FROM") <> "" Then strTmp = strTmp & "เดือน " & LongMonthTH(mParam("MONTH_FROM")) & IIf(mParam("MONTH_TO") <> mParam("MONTH_FROM"), "-" & LongMonthTH(mParam("MONTH_TO")), "") & ", "
            
            strTmp = strTmp & "รหัสอ้างอิงประเภทอาคารสถานที่ " & mParam("BUILD_TYPE_NAME")
            
      If mParam("DATA_GROUP") <> "" Then
                strTmp = strTmp & ", ประเภท "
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

      Call .AddTable("<100|;", "", strTmp, pcol())
      If check <> mCArray.ItemCount Or mCArray.ItemCount = 0 Then Call PrintHeader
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


Dim pcol() As Long
Dim tbdTemp As TableBorderSettings
Dim strprint  As String
Dim sTableHead As String

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
   .Orientation = C_ORIENTATION
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER - 1
   mvsp.FontBold = True
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   
   .FontBold = True
   strprint = "ลำดับที่|ประ" & vbCrLf & "เภท|รายการ|อายุ การใช้งาน|วันที่ได้มา|ราคาได้มา|ค่าเสื่อมสะสม|วันที่จำหน่าย|ราคาจำหน่าย|ราคาได้มา" & vbCrLf & "(สินทรัพย์" & vbCrLf & "จำหน่าย)|เลขที่ใบเสร็จรับเงิน"
   Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
   
   End With

   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub










