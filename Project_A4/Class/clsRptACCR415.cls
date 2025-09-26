VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR415"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private mRptDpFormular As clsRptDpFormular
Private Const MODULE_NAME = "clsRptACCR415"
Private Const SCREEN_ID = "ACCR415"
Private Const TITLE_NAME = "รายงานรายละเอียดค่าเสื่อมราคาเครื่องจักรกล (รูปแบบที่ 2)"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String
Private DETAIL_FORMAT_ADJ As String
Private SUM_FORMAT As String

Private mCArray As CgrdArray
Private mCArray2 As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnPrintFormular As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Dim stmp As String
Private sFirst_date As String
Private sLast_date As String
Private sBfLast_date As String

Private blnLastRecord As Boolean

Dim check As Double
Dim rowCount As Long
Dim tmpi As Long
Dim tmphead As String

Private Enum COL
   C_EQUIP_FLAG
   C_EQ_TYPE_NAME
   C_EQ_TYPE_CODE
   C_RECEIPT_YEAR
   C_ECO_LIFE_DOH
   C_ORG_CODE
   C_ORG_FULLCODE
   C_ASSET_VALUE
   C_ASSET_DEC_INC
   C_ASSET_INC
   C_ASSET_DEC
   C_DEPREC_FORWARD
   C_DEPREC_VALUE
   C_REMARK
   C_RECEIPT_DATE
   C_DISPOSAL_DATE
   C_DOH_NO
   C_DEPREC_ACCR
   C_DEPREC_RATE
   count
End Enum

Private Enum DCOL
   C_RATE_CODE
   C_DESCRIPTION
   C_DCOUNT
End Enum

Private sumAssetValue As Double
Private sumAssetInc As Double
Private sumAssetDec As Double
Private totAssetValue As Double
Private sumDeprecForward As Double
Private sumDeprecValue As Double
Private sumDeprecSold As Double
Private sumDeprecAccr As Double
Private sumAssetRemain As Double

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mRptDpFormular = New clsRptDpFormular
   mblnPrintHeader = True
   mblnNewPage = True
   mblnBfooter = True
   mblnPrintFormular = False
   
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
   Set mRptDpFormular = Nothing
   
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
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim rowCount As Long
Dim rowCount2 As Long

GetData = False

   Set mCArray = New CgrdArray
   Set mCArray2 = New CgrdArray
   
   Call mCArray.init(COL.count)
   Call mCArray2.init(DCOL.C_DCOUNT)
   
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_FROM", mParam("MONTH_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_TO", mParam("MONTH_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_FULLCODE_FROM", mParam("ORG_FULLCODE_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_FULLCODE_TO", mParam("ORG_FULLCODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIPT_DATE_FROM", DateDMY2YMD(mParam("RECEIPT_DATE_FROM"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIPT_DATE_TO", DateDMY2YMD(mParam("RECEIPT_DATE_TO"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_DATE_FROM", DateDMY2YMD(mParam("DISPOSAL_DATE_FROM"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_DATE_TO", DateDMY2YMD(mParam("DISPOSAL_DATE_TO"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", "F") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", mParam("EQ_TYPE_CODE_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", mParam("EQ_TYPE_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", "2") Then GoTo BEFORE_EXIT
   If mParam("DOH_NO") <> gConstMachineFormat9 Then
      If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", Unformat_DOH_NO(mParam("DOH_NO"))) Then GoTo BEFORE_EXIT
   End If
   If Not CallService(gSaSc, "A4_RepACCR415", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   

'   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   rowCount2 = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_2"))
   sFirst_date = ThaiShortDate2(SASDGetValue(gSaSc, rcode, "FIRST_DATE"))
   sLast_date = ThaiShortDate2(SASDGetValue(gSaSc, rcode, "LAST_DATE"))
   sBfLast_date = ThaiShortDate2((val(mParam("BUDGET_YEAR")) - 544) & "-09-30")
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.C_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(COL.C_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(COL.C_EQUIP_FLAG, "EQUIP_FLAG")
   Call cls.SetValue(COL.C_RECEIPT_YEAR, "RECEIPT_YEAR")
   Call cls.SetValue(COL.C_ECO_LIFE_DOH, "ECO_LIFE_DOH")
   Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.C_ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.C_ASSET_VALUE, "ASSET_VALUE")
   Call cls.SetValue(COL.C_ASSET_DEC_INC, "ASSET_DEC_INC")
   Call cls.SetValue(COL.C_ASSET_INC, "ASSET_INC")
   Call cls.SetValue(COL.C_ASSET_DEC, "ASSET_DEC")
   Call cls.SetValue(COL.C_DEPREC_FORWARD, "DEPREC_FORWARD")
   Call cls.SetValue(COL.C_DEPREC_VALUE, "DEPREC_VALUE")
   Call cls.SetValue(COL.C_REMARK, "REMARK")
   Call cls.SetValue(COL.C_RECEIPT_DATE, "RECEIPT_DATE")
   Call cls.SetValue(COL.C_DISPOSAL_DATE, "DISPOSAL_DATE")
   Call cls.SetValue(COL.C_DOH_NO, "DOH_NO")
   Call cls.SetValue(COL.C_DEPREC_ACCR, "DEPREC_ACCR")
   Call cls.SetValue(COL.C_DEPREC_RATE, "DEPREC_RATE")
   
'    'Output
   For i = 0 To rowCount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.C_DOH_NO) = Format_Machine(cls.GetValue(COL.C_DOH_NO))
      pData(COL.C_EQ_TYPE_NAME) = cls.GetValue(COL.C_EQ_TYPE_NAME)
      pData(COL.C_EQ_TYPE_CODE) = cls.GetValue(COL.C_EQ_TYPE_CODE)
      pData(COL.C_EQUIP_FLAG) = cls.GetValue(COL.C_EQUIP_FLAG)
      pData(COL.C_RECEIPT_YEAR) = cls.GetValue(COL.C_RECEIPT_YEAR)
      pData(COL.C_ECO_LIFE_DOH) = cls.GetValue(COL.C_ECO_LIFE_DOH)
      pData(COL.C_ORG_CODE) = cls.GetValue(COL.C_ORG_CODE)
      pData(COL.C_ORG_FULLCODE) = cls.GetValue(COL.C_ORG_FULLCODE)
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)
      pData(COL.C_DISPOSAL_DATE) = cls.GetValue(COL.C_DISPOSAL_DATE)
      pData(COL.C_RECEIPT_DATE) = cls.GetValue(COL.C_RECEIPT_DATE)
      pData(COL.C_ASSET_VALUE) = Format_Money(cls.GetValue(COL.C_ASSET_VALUE))
      pData(COL.C_ASSET_DEC_INC) = Format_Money(cls.GetValue(COL.C_ASSET_DEC_INC))
      pData(COL.C_ASSET_INC) = Format_Money(cls.GetValue(COL.C_ASSET_INC))
      pData(COL.C_ASSET_DEC) = Format_Money(cls.GetValue(COL.C_ASSET_DEC))
      pData(COL.C_DEPREC_FORWARD) = Format_Money(cls.GetValue(COL.C_DEPREC_FORWARD))
      pData(COL.C_DEPREC_VALUE) = Format_Money(cls.GetValue(COL.C_DEPREC_VALUE))
      pData(COL.C_DEPREC_ACCR) = Format_Money(cls.GetValue(COL.C_DEPREC_ACCR))
      pData(COL.C_DEPREC_RATE) = cls.GetValue(COL.C_DEPREC_RATE)
      
      mCArray.Add pData
   Next i

   'รายละเอียดวิธีการคิดค่าเสื่อมราคาสินทรัพย์
   Set cls2 = New clsPipeData
   Call cls2.init(gSaSc, ColumnPipe, rowCount2, DCOL.C_DCOUNT, rcode)
   Call cls2.SetValue(DCOL.C_RATE_CODE, "RATE_CODE")
   Call cls2.SetValue(DCOL.C_DESCRIPTION, "DESCRIPTION")
   ReDim pData(0 To DCOL.C_DCOUNT) As String
   For i = 0 To rowCount2 - 1
      pData(DCOL.C_RATE_CODE) = cls2.GetValue(DCOL.C_RATE_CODE)
      pData(DCOL.C_DESCRIPTION) = cls2.GetValue(DCOL.C_DESCRIPTION)
      
      mCArray2.Add pData
   Next i

'   'Summary Data
'   sumAssetValue = val(SASDGetValue(gSaSc, rcode, "SUM_ASSET_VALUE"))
'   sumAssetInc = val(SASDGetValue(gSaSc, rcode, "SUM_ASSET_INC"))
'   sumAssetDec = val(SASDGetValue(gSaSc, rcode, "SUM_ASSET_DEC"))
'   totAssetValue = val(SASDGetValue(gSaSc, rcode, "TOT_ASSET_VALUE"))
'   sumDeprecForward = val(SASDGetValue(gSaSc, rcode, "SUM_DEPREC_FORWARD"))
'   sumDeprecValue = val(SASDGetValue(gSaSc, rcode, "SUM_DEPREC_VALUE"))
'   sumDeprecSold = val(SASDGetValue(gSaSc, rcode, "SUM_DEPREC_SOLD"))
'   sumDeprecAccr = val(SASDGetValue(gSaSc, rcode, "SUM_DEPREC_ACCR"))
'   sumAssetRemain = sumAssetValue - sumDeprecAccr
   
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
Dim currDohNo As String
Dim sOrder As String
Dim strprint As String
Dim pcol() As Long
Dim tmpDate As String
Dim strDate As String
Dim oldReqname As String
Dim tmpPrint As String
Dim sRemark As String
Dim count As Long
Dim count2 As Long
Dim Asum As Double
Dim Dsum As Double
Dim Tsum As Double
Dim sum1 As Double
Dim sum2 As Double
Dim sum3 As Double
Dim sum31 As Double
Dim sum4 As Double
Dim sum5 As Double
Dim sum6 As Double
Dim sum61 As Double
Dim sum7 As Double
Dim sum8 As Double
Dim sumbot As Double

   C_HEAD_FILE_FORMAT = "^100|" & VSP_NEW_LINE
   COLUMN_FORMAT = "!0|^3.5|^8|^3.5|^4|^8|^7|^7|^8|^8|^8|^8|^8|^8|^6|^7|^!7" & VSP_NEW_LINE
   DETAIL_FORMAT = "!0|^3.5|^8|^3.5|^4|>8|>7|>7|>8|>8|>8|>8|>8|>8|^6|^7|^!7" & VSP_NEW_LINE
   SUM_FORMAT = "!0|^0|^0|^0|^20|>8|>7|>7|>8|>8|>8|>8|>8|>8|^6|^7|^!7" & VSP_NEW_LINE
   DETAIL_FORMAT_ADJ = "0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0.86"
   
   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL - 2
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
          .FontBold = False

      '=======================================
      ' Data ที่ได้จาก Service ต้อง * 100 แล้ว / 100 ก่อน Print เพื่อแก้ปัญหา VB Sum ทศนิยม 2 หลัก แล้วมี Error ปัดทศนิยมผิด
      '=======================================
            blnLastRecord = False
            For i = 1 To mCArray.ItemCount
               'New =============================
               If mCArray(i, COL.C_DOH_NO) <> currDohNo Then
                  count = count + 1
                  sOrder = CStr(count)
                  If mCArray(i, COL.C_DISPOSAL_DATE) <> "" Then
                      count2 = count2 + 1
                  End If
               Else
                  sOrder = ""
               End If
               currDohNo = mCArray(i, COL.C_DOH_NO)
               '==================================
               
                Asum = (CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE))) * 100) _
                                 + (CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC_INC))) * 100)
                Dsum = (CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD))) * 100) _
                                 + (CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE))) * 100) _
                                 - (CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_ACCR))) * 100)
                Tsum = Asum - Dsum
                sum2 = sum2 + (CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE))) * 100)
                sum3 = sum3 + (CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_INC))) * 100)
                sum31 = sum31 + (CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC))) * 100)
                sum4 = sum4 + Asum
                sum5 = sum5 + (CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD))) * 100)
                sum6 = sum6 + (CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE))) * 100)
                sum61 = sum61 + (CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_ACCR))) * 100)
                sum7 = sum7 + Dsum
                sum8 = sum8 + Tsum
                sRemark = mCArray(i, COL.C_DEPREC_RATE)
                If mCArray(i, COL.C_REMARK) <> "" Then
                    If sRemark <> "" Then sRemark = sRemark & " / "
                    sRemark = sRemark & mCArray(i, COL.C_REMARK)
                End If

                If mCArray(i, COL.C_ASSET_VALUE) = "-" Then mCArray(i, COL.C_ASSET_VALUE) = ""
                If mCArray(i, COL.C_ASSET_DEC_INC) = "-" Then mCArray(i, COL.C_ASSET_DEC_INC) = ""
                If mCArray(i, COL.C_ASSET_INC) = "-" Then mCArray(i, COL.C_ASSET_INC) = ""
                If mCArray(i, COL.C_ASSET_DEC) = "-" Then mCArray(i, COL.C_ASSET_DEC) = ""
                If mCArray(i, COL.C_DEPREC_FORWARD) = "-" Then mCArray(i, COL.C_DEPREC_FORWARD) = ""
                If mCArray(i, COL.C_DEPREC_VALUE) = "-" Then mCArray(i, COL.C_DEPREC_VALUE) = ""
                If mCArray(i, COL.C_DEPREC_ACCR) = "-" Then mCArray(i, COL.C_DEPREC_ACCR) = ""

                strprint = "|" & sOrder
                If mCArray(i, COL.C_EQUIP_FLAG) = "E" Then
                   'count = count + 1
                   'strprint = strprint & count & "|" & mCArray(i, COL.C_DOH_NO) & "|"
                   strprint = strprint & "|" & mCArray(i, COL.C_DOH_NO) & "|"
                Else
                   strprint = strprint & "|" & "ปรับปรุงสภาพ" & vbCrLf & mCArray(i, COL.C_DOH_NO) & "|"
                End If
'                If mCArray(i, COL.C_EQUIP_FLAG) = "E" And mCArray(i, COL.C_DISPOSAL_DATE) <> "" Then
'                   count2 = count2 + 1
'                End If
                        
                strprint = strprint & _
                              mCArray(i, COL.C_ORG_CODE) & "|" & mCArray(i, COL.C_ECO_LIFE_DOH) & "|" & _
                              mCArray(i, COL.C_ASSET_VALUE) & "|" & mCArray(i, COL.C_ASSET_INC) & "|" & mCArray(i, COL.C_ASSET_DEC) & "|"
                              
                If CompareDouble(Asum, 0) Then
                    If mCArray(i, COL.C_ASSET_VALUE) = "" And mCArray(i, COL.C_ASSET_DEC_INC) = "" Then
                        strprint = strprint & "|"
                    Else
                        strprint = strprint & "0.00|"
                    End If
                Else
                    strprint = strprint & Format_Money(CStr(Asum / 100)) & "|"
                End If
                
                strprint = strprint & mCArray(i, COL.C_DEPREC_FORWARD) & "|" & mCArray(i, COL.C_DEPREC_VALUE) & "|" & mCArray(i, COL.C_DEPREC_ACCR) & "|"
                
                If CompareDouble(Dsum, 0) Then
                    If mCArray(i, COL.C_DEPREC_FORWARD) = "" And mCArray(i, COL.C_DEPREC_VALUE) = "" Then
                        strprint = strprint & "|"
                    Else
                        strprint = strprint & "0.00|"
                    End If
                Else
                    strprint = strprint & Format_Money(CStr(Dsum / 100)) & "|"
                End If
                
                If CompareDouble(Tsum, 0) Then
                    If mCArray(i, COL.C_ASSET_VALUE) = "" And mCArray(i, COL.C_ASSET_DEC_INC) = "" And _
                       mCArray(i, COL.C_DEPREC_FORWARD) = "" And mCArray(i, COL.C_DEPREC_VALUE) = "" Then
                        strprint = strprint & "|"
                    Else
                        strprint = strprint & "0.00|"
                    End If
                Else
                    strprint = strprint & Format_Money(CStr(Tsum / 100)) & "|"
                End If
                
                If mCArray(i, COL.C_RECEIPT_DATE) <> "" Then
                    strprint = strprint & ThaiShortDate2(mCArray(i, COL.C_RECEIPT_DATE)) & "|"
                Else
                    strprint = strprint & "|"
                End If
                If mCArray(i, COL.C_DISPOSAL_DATE) <> "" Then
                    strprint = strprint & ThaiShortDate2(mCArray(i, COL.C_DISPOSAL_DATE)) & "|"
                Else
                    strprint = strprint & "|"
                End If
                
                strprint = strprint & sRemark & "|" & VSP_NEW_LINE
                                   
                If i <> mCArray.ItemCount Then
                    Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), DETAIL_FORMAT_ADJ)
                    check = i
                End If
                
          Next i
         
         tmpPrint = strprint
         
         sum2 = sum2 / 100
         sum3 = sum3 / 100
         sum31 = sum31 / 100
         sum4 = sum4 / 100
         sum5 = sum5 / 100
         sum6 = sum6 / 100
         sum61 = sum61 / 100
         sum7 = sum7 / 100
         sum8 = sum8 / 100
         
         strprint = "||||รวม|" & _
                           Format_Money(CStr(sum2)) & "|" & Format_Money(CStr(sum3)) & "|" & Format_Money(CStr(sum31)) & "|" & _
                           Format_Money(CStr(sum4)) & "|" & Format_Money(CStr(sum5)) & "|" & _
                           Format_Money(CStr(sum6)) & "|" & Format_Money(CStr(sum61)) & "|" & _
                           Format_Money(CStr(sum7)) & "|" & Format_Money(CStr(sum8)) & "|||" & VSP_NEW_LINE
                           
'         strprint = "||||รวม|" & _
'                        Format_Money(CStr(sumAssetValue)) & "|" & Format_Money(CStr(sumAssetInc)) & "|" & Format_Money(CStr(sumAssetDec)) & "|" & _
'                        Format_Money(CStr(totAssetValue)) & "|" & Format_Money(CStr(sumDeprecForward)) & "|" & _
'                        Format_Money(CStr(sumDeprecValue)) & "|" & Format_Money(CStr(sumDeprecSold)) & "|" & _
'                        Format_Money(CStr(sumDeprecAccr)) & "|" & Format_Money(CStr(sumAssetRemain)) & "|||" & VSP_NEW_LINE
                                    
'         sumAssetValue = val(SASDGetValue(gSaSc, rcode, "SUM_ASSET_VALUE"))
'         sumAssetInc = val(SASDGetValue(gSaSc, rcode, "SUM_ASSET_INC"))
'         sumAssetDec = val(SASDGetValue(gSaSc, rcode, "SUM_ASSET_DEC"))
'         totAssetValue = val(SASDGetValue(gSaSc, rcode, "TOT_ASSET_VALUE"))
'         sumDeprecForward = val(SASDGetValue(gSaSc, rcode, "SUM_DEPREC_FORWARD"))
'         sumDeprecValue = val(SASDGetValue(gSaSc, rcode, "SUM_DEPREC_VALUE"))
'         sumDeprecSold = val(SASDGetValue(gSaSc, rcode, "SUM_DEPREC_SOLD"))
'         sumDeprecAccr = val(SASDGetValue(gSaSc, rcode, "SUM_DEPREC_ACCR"))
'
         If .currentY + _
            CalTextHeight(SUM_FORMAT, strprint) + _
            CalTextHeight(DETAIL_FORMAT, tmpPrint) + _
            CalTextHeight(DETAIL_FORMAT, "||||||||||||||||") > .PageHeightBeforeNewPage Then
            .NewPage
         End If
         
         Call .AddTable_MAdj(DETAIL_FORMAT, tmpPrint, pcol(), "")
         check = check + 1
         
         .TableBorder = tbColumns
         
         Call .AddTable_MAdj(SUM_FORMAT, strprint, pcol(), "")
         Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 17)
         check = check + 1
         
         sumbot = count - count2
         .TableBorder = tbNone
         strprint = "รวมเครื่องจักรกล                    " & count & " - " & count2 & " = " & sumbot & " คัน/เครื่อง|" & VSP_NEW_LINE
         Call .AddTable_MAdj("100" & VSP_NEW_LINE, strprint, pcol(), "")
         
 '============================================================================
         mblnPrintHeader = False
         
         
         .NewPage
         Call PrintDeprecFormular
                  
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

Private Sub PrintDeprecFormular()
On Error GoTo ErrHandle

   Call mRptDpFormular.PrintDeprecFormular(mblnPrintFormular, mvsp, mCArray2)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDeprecFormular")
   Err.Raise gErrhandler.LastErrNo, "PrintDeprecFormular", gErrhandler.LastErrMsg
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
   
        If Not mblnPrintFormular Then
              .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False) And IIf(mblnPrintHeader = False, False, True)
        Else
              .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
        End If
        
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP

      ' Print Report Name
        Call .AddTable("^100|" & VSP_NEW_LINE, "", TITLE_NAME & "|" & VSP_NEW_LINE, pcol())
        strTmp = "|ปีงบประมาณ " & mParam("BUDGET_YEAR")
        If mParam("MONTH_FROM") <> "" Then
        strTmp = strTmp & " เดือน" & LongMonthTH(mParam("MONTH_FROM"))
           If mParam("MONTH_TO") <> mParam("MONTH_FROM") Then strTmp = strTmp & " - " & LongMonthTH(mParam("MONTH_TO"))
        End If
            
      'Print Page Number And Print Dattime
      .StartTable
         Call .AddTable("^25|^50|>25|" & VSP_NEW_LINE, "", strTmp & "|วันที่พิมพ์ " & GetServerUserDate(True) & VSP_NEW_LINE, pcol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable


      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      Call .FreeLine
            
      blnHaveData = False
      strTmp = "เงื่อนไข : " 'ปีงบประมาณ " & mParam("BUDGET_YEAR")
'            If mParam("MONTH_FROM") <> "" Then
'               strTmp = strTmp & "เดือน " & LongMonthTH(mParam("MONTH_FROM")) & " ถึง " & LongMonthTH(mParam("MONTH_TO"))
'               blnHaveData = True
'            End If
            
            If mParam("ORG_FULLCODE_FROM") <> "" Then
               strTmp = strTmp & IIf(blnHaveData, ", ", "")
               strTmp = strTmp & "ศูนย์เครื่องจักรกล " & Format_Org(mParam("ORG_FULLCODE_FROM")) & " " & mParam("ORG_NAME_FROM") & _
                               IIf(mParam("ORG_FULLCODE_TO") <> mParam("ORG_FULLCODE_FROM"), " ถึง " & Format_Org(mParam("ORG_FULLCODE_TO")) & " " & mParam("ORG_NAME_TO"), "")
               blnHaveData = True
            End If
            
            If mParam("EQ_TYPE_CODE_FROM") <> "" Then
               strTmp = strTmp & IIf(blnHaveData, ", ", "")
               strTmp = strTmp & "รหัสประเภทเครื่องจักรกล " & mParam("EQ_TYPE_CODE_FROM") & IIf(mParam("EQ_TYPE_CODE_TO") <> mParam("EQ_TYPE_CODE_FROM"), " ถึง " & mParam("EQ_TYPE_CODE_TO"), "")
               blnHaveData = True
            End If
            
            If mParam("DOH_NO") <> gConstMachineFormat9 Then
               strTmp = strTmp & IIf(blnHaveData, ", ", "")
               strTmp = strTmp & "หมายเลขเครื่องจักรกล " & mParam("DOH_NO")
               blnHaveData = True
            End If
            
'            If mParam("RECEIPT_DATE_FROM") <> gConstMskDate Then
'               strTmp = strTmp & IIf(blnHaveData, ", ", "")
'               strTmp = strTmp & "วันที่ตรวจรับ " & mParam("RECEIPT_DATE_FROM") & IIf(mParam("RECEIPT_DATE_TO") <> mParam("RECEIPT_DATE_TO"), " ถึง " & mParam("RECEIPT_DATE_TO"), "")
'               blnHaveData = True
'            End If
'
'            If mParam("DISPOSAL_DATE_FROM") <> gConstMskDate Then
'               strTmp = strTmp & IIf(blnHaveData, ", ", "")
'               strTmp = strTmp & "วันที่จำหน่าย " & mParam("DISPOSAL_DATE_FROM") & IIf(mParam("DISPOSAL_DATE_TO") <> mParam("DISPOSAL_DATE_FROM"), " ถึง " & mParam("DISPOSAL_DATE_FROM"), "")
'               blnHaveData = True
'            End If
'
            
            If mParam("RECEIPT_DATE_FROM") <> gConstMskDate Then
               strTmp = strTmp & IIf(blnHaveData, ", ", "")
               strTmp = strTmp & "วันที่ตรวจรับ " & mParam("RECEIPT_DATE_FROM") & " ถึง " & mParam("RECEIPT_DATE_TO")
               blnHaveData = True
            End If

            If mParam("DISPOSAL_DATE_FROM") <> gConstMskDate Then
               strTmp = strTmp & IIf(blnHaveData, ", ", "")
               strTmp = strTmp & "วันที่จำหน่าย " & mParam("DISPOSAL_DATE_FROM") & " ถึง " & mParam("DISPOSAL_DATE_TO")
            End If
'
            strTmp = strTmp & "|" & VSP_NEW_LINE

      'print Condition
      If mblnPrintHeader Then
         Call .AddTable("<100|" & VSP_NEW_LINE, "", strTmp, pcol())
      End If
      
      If check <= mCArray.ItemCount Then Call PrintHeader
      If Not mblnPrintHeader Then Call PrintHeaderFormular
      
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
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER - 2
   mvsp.FontBold = True
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
  
         Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 17)
         strprint = "|ลำดับ|หมายเลข|หน่วย|อายุ|ทรัพย์สินยกมา|ทรัพย์สินเพิ่ม|ทรัพย์สินลด|รวมทรัพย์สิน|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ทรัพย์สินสุทธิ|วันที่ได้มา|วันที่จำหน่าย|บัญชีอัตรา"
         Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
         strprint = "|ที่|เครื่องจักรกล|งาน|การ|"
         If sFirst_date <> "" Then
               strprint = strprint & sFirst_date & "|"
               Else: strprint = strprint & "|"
         End If
         If mParam("MONTH_FROM") = "" Then
               strprint = strprint & "ระหว่างปี|ระหว่างปี|"
         Else: strprint = strprint & "ระหว่างเดือน|ระหว่างเดือน|"
         End If
         If sLast_date <> "" Then
               strprint = strprint & "ณ " & "|"
               Else: strprint = strprint & "|"
         End If
         strprint = strprint & "ยกมา|"
         If mParam("MONTH_FROM") <> "" Then
            strprint = strprint & "เดือน " & ShortMonthTH(mParam("MONTH_FROM")) & IIf(mParam("MONTH_TO") <> mParam("MONTH_FROM"), "-" & ShortMonthTH(mParam("MONTH_TO")), "") & "|"
         Else: strprint = strprint & "ปี " & mParam("BUDGET_YEAR") & "|"
         End If
         strprint = strprint & "สะสมลดลง|สะสม ณ|"
         If sLast_date <> "" Then
               strprint = strprint & "ณ" & "|"
         Else: strprint = strprint & "|"
         End If
         strprint = strprint & "||ค่าเสื่อม/"
         Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
         
         strprint = "||||ใช้งาน||||"
         If sLast_date <> "" Then
                strprint = strprint & sLast_date & "|"
'               strprint = strprint & sBfLast_date & "|"
               Else: strprint = strprint & "|"
         End If
         If sFirst_date <> "" Then
            strprint = strprint & sFirst_date & "||จากขาย|"
         Else
            strprint = strprint & "||จากขาย|"
         End If
         If mParam("MONTH_FROM") <> "" Then
               strprint = strprint & "เดือน " & ShortMonthTH(mParam("MONTH_FROM")) & "|"
               Else: strprint = strprint & sLast_date & "|"
         End If
         If sLast_date <> "" Then
               strprint = strprint & sLast_date & "|"
               Else: strprint = strprint & "|"
         End If
         strprint = strprint & "||หมายเหตุ"
         Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 17)

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderFormular()
On Error GoTo ErrHandle

   Call mRptDpFormular.PrintHeaderFormular(mvsp)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderFormular")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderFormular", gErrhandler.LastErrMsg
End Sub

Private Function CalTextHeight(ByVal textFormat As String, ByVal textCal As String) As Double
    Dim pcol() As Long
    mvsp.CalcTable = VSP_CalTable(textFormat, mvsp.PageWidth - mvsp.MarginLeft - mvsp.MarginRight, pcol(), VSP_NEW_LINE) & textCal
    CalTextHeight = mvsp.TextHei
End Function











