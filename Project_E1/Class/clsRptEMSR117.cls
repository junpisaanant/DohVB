VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR117"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptEMSR117"
Private Const SCREEN_ID = "EMSR117"
Private Const TITLE_NAME = "ค่าเสื่อมราคาเครื่องจักรกล"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String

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
Dim stmp As String
Private sFirst_date As String
Private sLast_date As String
Private mOrgCode As String
Private mOrgName As String

Private blnLastRecord As Boolean

Dim check As Double
Dim Rowcount As Long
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
   C_ORG_NAME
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
Dim cls As clsPipeData
Dim Rowcount As Long

GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.init(COL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "RENT_COND_CODE", mParam("RENT_COND_CODE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK", mParam("ORG_TASK_CODE")) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_FROM", mParam("MONTH_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH_TO", mParam("MONTH_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_FULLCODE_FROM", mParam("ORG_FULLCODE_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_FULLCODE_TO", mParam("ORG_FULLCODE_TO")) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   
   'If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", mParam("EQ_TYPE_CODE_FROM")) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", mParam("EQ_TYPE_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", "1") Then GoTo BEFORE_EXIT
'   If mParam("DOH_NO") <> gConstMachineFormat9 Then
'      'If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", Unformat_DOH_NO(mParam("DOH_NO"))) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", Format_MachineEx(mParam("DOH_NO"))) Then GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "A4_RepACCR402", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   

'   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   sFirst_date = Internal2THShortDate(SASDGetValue(gSaSc, rcode, "FIRST_DATE"))
   sLast_date = Internal2THShortDate(SASDGetValue(gSaSc, rcode, "LAST_DATE"))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.C_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(COL.C_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(COL.C_EQUIP_FLAG, "EQUIP_FLAG")
   Call cls.SetValue(COL.C_RECEIPT_YEAR, "RECEIPT_YEAR")
   Call cls.SetValue(COL.C_ECO_LIFE_DOH, "ECO_LIFE_DOH")
   Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.C_ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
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
   
'    'Output
   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.C_DOH_NO) = Format_MachineEx(cls.GetValue(COL.C_DOH_NO))
      pData(COL.C_EQ_TYPE_NAME) = cls.GetValue(COL.C_EQ_TYPE_NAME)
      pData(COL.C_EQ_TYPE_CODE) = cls.GetValue(COL.C_EQ_TYPE_CODE)
      pData(COL.C_EQUIP_FLAG) = cls.GetValue(COL.C_EQUIP_FLAG)
      pData(COL.C_RECEIPT_YEAR) = cls.GetValue(COL.C_RECEIPT_YEAR)
      pData(COL.C_ECO_LIFE_DOH) = cls.GetValue(COL.C_ECO_LIFE_DOH)
      pData(COL.C_ORG_CODE) = cls.GetValue(COL.C_ORG_CODE)
      pData(COL.C_ORG_FULLCODE) = cls.GetValue(COL.C_ORG_FULLCODE)
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)
      pData(COL.C_DISPOSAL_DATE) = cls.GetValue(COL.C_DISPOSAL_DATE)
      pData(COL.C_RECEIPT_DATE) = cls.GetValue(COL.C_RECEIPT_DATE)
      pData(COL.C_ASSET_VALUE) = Format_Money(cls.GetValue(COL.C_ASSET_VALUE))
      pData(COL.C_ASSET_DEC_INC) = Format_Money(cls.GetValue(COL.C_ASSET_DEC_INC))
      pData(COL.C_ASSET_INC) = Format_Money(cls.GetValue(COL.C_ASSET_INC))
      pData(COL.C_ASSET_DEC) = Format_Money(cls.GetValue(COL.C_ASSET_DEC))
      pData(COL.C_DEPREC_FORWARD) = Format_Money(cls.GetValue(COL.C_DEPREC_FORWARD))
      pData(COL.C_DEPREC_VALUE) = Format_Money(cls.GetValue(COL.C_DEPREC_VALUE))
      mCArray.Add pData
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
Dim strprint As String
Dim pcol() As Long
Dim tmpDate As String
Dim strDate As String
Dim oldReqname As String
Dim formatSum As String
Dim tmpPrint As String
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
Dim sum7 As Double
Dim sum8 As Double
Dim sumbot As Double

Dim sum2dtl As Double
Dim sum3dtl As Double
Dim sum31dtl As Double
Dim sum4dtl As Double
Dim sum5dtl As Double
Dim sum6dtl As Double
Dim sum7dtl As Double
Dim sum8dtl As Double

Dim orgCodeLast As String
Dim orgNameLast As String
Dim dohCount As Integer

      C_HEAD_FILE_FORMAT = "^100|" & VSP_NEW_LINE
      COLUMN_FORMAT = "!0|^3.5|^8|^3.5|^4|^8|^7|^7|^8|^8|^7|^8|^8|^7|^7|^!6" & VSP_NEW_LINE
      DETAIL_FORMAT = "!0|^3.5|^8|^3.5|^4|>8|>7|>7|>8|>8|>7|>8|>8|^7|^7|^!6" & VSP_NEW_LINE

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
      
      If mCArray.ItemCount > 0 Then
         mOrgCode = mCArray(1, COL.C_ORG_FULLCODE)
         mOrgName = mCArray(1, COL.C_ORG_NAME)
      End If
      
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 12 'G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         

          .TableBorder = tbAll
          .FontBold = False

      '=======================================
            blnLastRecord = False
            For i = 1 To mCArray.ItemCount
               mOrgCode = mCArray(i, COL.C_ORG_FULLCODE)
               mOrgName = mCArray(i, COL.C_ORG_NAME)

               If mOrgCode <> orgCodeLast And orgCodeLast <> "" Then
               
                     tmpPrint = "รวมศูนย์ฯ " & Format_Org(orgCodeLast) & " มีเครื่องจักร " & count & " เครื่อง/คัน"
                     formatSum = "!0|^20|>8|>7|>7|>8|>8|>7|>8|>8|^7|^7|^!6" & VSP_NEW_LINE
         
                     strprint = "|" & tmpPrint & "|" & _
                                 Format_Money(CStr(sum2dtl)) & "|" & Format_Money(CStr(sum3dtl)) & "|" & Format_Money(CStr(sum31dtl)) & "|" & _
                                 Format_Money(CStr(sum4dtl)) & "|" & Format_Money(CStr(sum5dtl)) & "|" & _
                                 Format_Money(CStr(sum6dtl)) & "|" & Format_Money(CStr(sum7dtl)) & "|" & _
                                 Format_Money(CStr(sum8dtl)) & "|||" & VSP_NEW_LINE
                     
                     .ForceExportData = False
                     .ForcePrintData = True
                     
                     Call .AddTable_MAdj(formatSum, strprint, pcol(), "")
                     
                     strprint = tmpPrint & "||||||" & _
                                 Format_Money(CStr(sum2dtl)) & "|" & Format_Money(CStr(sum3dtl)) & "|" & Format_Money(CStr(sum31dtl)) & "|" & _
                                 Format_Money(CStr(sum4dtl)) & "|" & Format_Money(CStr(sum5dtl)) & "|" & _
                                 Format_Money(CStr(sum6dtl)) & "|" & Format_Money(CStr(sum7dtl)) & "|" & _
                                 Format_Money(CStr(sum8dtl)) & "|||" & VSP_NEW_LINE
                     
                     .ForceExportData = True
                     .ForcePrintData = False
                     
                     Call .AddTable("^0|^0|^0|^0|" & formatSum, "", strprint, pcol(), "")
                     
                     .ForcePrintData = True
                     
                     sum2dtl = 0
                     sum3dtl = 0
                     sum31dtl = 0
                     sum4dtl = 0
                     sum5dtl = 0
                     sum6dtl = 0
                     sum7dtl = 0
                     sum8dtl = 0
                     count = 0
                     .NewPage
                     
               End If
            
                Asum = CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE))) + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC_INC)))
                Dsum = CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD))) + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE)))
                Tsum = Asum - Dsum
                sum2 = sum2 + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE)))
                sum3 = sum3 + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_INC)))
                sum31 = sum31 + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC)))
                sum4 = sum4 + Asum
                sum5 = sum5 + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD)))
                sum6 = sum6 + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE)))
                sum7 = sum7 + Dsum
                sum8 = sum8 + Tsum

               'Group By Org
               sum2dtl = sum2dtl + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_VALUE)))
               sum3dtl = sum3dtl + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_INC)))
               sum31dtl = sum31dtl + CDbl(Unformat_Money(mCArray(i, COL.C_ASSET_DEC)))
               sum4dtl = sum4dtl + Asum
               sum5dtl = sum5dtl + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_FORWARD)))
               sum6dtl = sum6dtl + CDbl(Unformat_Money(mCArray(i, COL.C_DEPREC_VALUE)))
               sum7dtl = sum7dtl + Dsum
               sum8dtl = sum8dtl + Tsum

               If mCArray(i, COL.C_ASSET_VALUE) = "-" Then mCArray(i, COL.C_ASSET_VALUE) = ""
               If mCArray(i, COL.C_ASSET_DEC_INC) = "-" Then mCArray(i, COL.C_ASSET_DEC_INC) = ""
               If mCArray(i, COL.C_ASSET_INC) = "-" Then mCArray(i, COL.C_ASSET_INC) = ""
               If mCArray(i, COL.C_ASSET_DEC) = "-" Then mCArray(i, COL.C_ASSET_DEC) = ""
               If mCArray(i, COL.C_DEPREC_FORWARD) = "-" Then mCArray(i, COL.C_DEPREC_FORWARD) = ""
               If mCArray(i, COL.C_DEPREC_VALUE) = "-" Then mCArray(i, COL.C_DEPREC_VALUE) = ""

               strprint = "|"
               If mCArray(i, COL.C_EQUIP_FLAG) = "E" Then
                  count = count + 1
                  dohCount = dohCount + 1
                  strprint = strprint & count & "|" & mCArray(i, COL.C_DOH_NO) & "|"
               Else
                  strprint = strprint & "|" & "ปรับปรุงสภาพ|"
               End If
               If mCArray(i, COL.C_EQUIP_FLAG) = "E" And mCArray(i, COL.C_DISPOSAL_DATE) <> "" Then
                  count2 = count2 + 1
               End If
                        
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
                    strprint = strprint & Format_Money(CStr(Asum)) & "|"
                End If
                
                strprint = strprint & mCArray(i, COL.C_DEPREC_FORWARD) & "|" & mCArray(i, COL.C_DEPREC_VALUE) & "|"
                
                If CompareDouble(Dsum, 0) Then
                    If mCArray(i, COL.C_DEPREC_FORWARD) = "" And mCArray(i, COL.C_DEPREC_VALUE) = "" Then
                        strprint = strprint & "|"
                    Else
                        strprint = strprint & "0.00|"
                    End If
                Else
                    strprint = strprint & Format_Money(CStr(Dsum)) & "|"
                End If
                
                If CompareDouble(Tsum, 0) Then
                    If mCArray(i, COL.C_ASSET_VALUE) = "" And mCArray(i, COL.C_ASSET_DEC_INC) = "" And _
                       mCArray(i, COL.C_DEPREC_FORWARD) = "" And mCArray(i, COL.C_DEPREC_VALUE) = "" Then
                        strprint = strprint & "|"
                    Else
                        strprint = strprint & "0.00|"
                    End If
                Else
                    strprint = strprint & Format_Money(CStr(Tsum)) & "|"
                End If
                
                If mCArray(i, COL.C_RECEIPT_DATE) <> "" Then
                    strprint = strprint & Internal2THShortDate(mCArray(i, COL.C_RECEIPT_DATE)) & "|"
                Else
                    strprint = strprint & "|"
                End If
                If mCArray(i, COL.C_DISPOSAL_DATE) <> "" Then
                    strprint = strprint & Internal2THShortDate(mCArray(i, COL.C_DISPOSAL_DATE)) & "|"
                Else
                    strprint = strprint & "|"
                End If
                
                strprint = strprint & mCArray(i, COL.C_REMARK) & "|" & VSP_NEW_LINE
                                   
'                If i <> mCArray.ItemCount Then
                    Call .AddExportCol("[" & Format_Org(mOrgCode) & "] " & mOrgName)
                    Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "")
                    check = i
'                End If
                
                orgCodeLast = mOrgCode
         Next i
         
'         If count > 0 Then
'            count = count - 1
'         End If
'         If dohCount > 0 Then
'            dohCount = dohCount - 1
'         End If
         
         tmpPrint = "รวมศูนย์ฯ " & Format_Org(orgCodeLast) & " มีเครื่องจักร " & count & " เครื่อง/คัน"
         formatSum = "!0|^20|>8|>7|>7|>8|>8|>7|>8|>8|^7|^7|^!6" & VSP_NEW_LINE

         strprint = "|" & tmpPrint & "|" & _
               Format_Money(CStr(sum2dtl)) & "|" & Format_Money(CStr(sum3dtl)) & "|" & Format_Money(CStr(sum31dtl)) & "|" & _
               Format_Money(CStr(sum4dtl)) & "|" & Format_Money(CStr(sum5dtl)) & "|" & _
               Format_Money(CStr(sum6dtl)) & "|" & Format_Money(CStr(sum7dtl)) & "|" & _
               Format_Money(CStr(sum8dtl)) & "|||" & VSP_NEW_LINE
         
         .ForceExportData = False
         .ForcePrintData = True
         
         Call .AddTable_MAdj(formatSum, strprint, pcol(), "")
         
         strprint = tmpPrint & "||||||" & _
                     Format_Money(CStr(sum2dtl)) & "|" & Format_Money(CStr(sum3dtl)) & "|" & Format_Money(CStr(sum31dtl)) & "|" & _
                     Format_Money(CStr(sum4dtl)) & "|" & Format_Money(CStr(sum5dtl)) & "|" & _
                     Format_Money(CStr(sum6dtl)) & "|" & Format_Money(CStr(sum7dtl)) & "|" & _
                     Format_Money(CStr(sum8dtl)) & "|||" & VSP_NEW_LINE
         
         .ForceExportData = True
         .ForcePrintData = False
         
         Call .AddTable("^0|^0|^0|^0|" & formatSum, "", strprint, pcol(), "")
         
         .ForcePrintData = True
         
         sum2dtl = 0
         sum3dtl = 0
         sum31dtl = 0
         sum4dtl = 0
         sum5dtl = 0
         sum6dtl = 0
         sum7dtl = 0
         sum8dtl = 0
         count = 0
              
         formatSum = "!0|<20|>8|>7|>7|>8|>8|>7|>8|>8|^7|^7|^!6" & VSP_NEW_LINE
         
         check = check + 1
         
         .TableBorder = tbColumns
         
         tmpPrint = "รวมเครื่องจักรกลทั้งหมด " & dohCount & " เครื่อง/คัน"
         strprint = "|" & tmpPrint & "|" & _
                     Format_Money(CStr(sum2)) & "|" & Format_Money(CStr(sum3)) & "|" & Format_Money(CStr(sum31)) & "|" & _
                     Format_Money(CStr(sum4)) & "|" & Format_Money(CStr(sum5)) & "|" & _
                     Format_Money(CStr(sum6)) & "|" & Format_Money(CStr(sum7)) & "|" & _
                     Format_Money(CStr(sum8)) & "|||" & VSP_NEW_LINE
                           
         .ForceExportData = False
         .ForcePrintData = True
         
         Call .AddTable_MAdj(formatSum, strprint, pcol(), "")
         
         strprint = tmpPrint & "||||||" & _
                  Format_Money(CStr(sum2)) & "|" & Format_Money(CStr(sum3)) & "|" & Format_Money(CStr(sum31)) & "|" & _
                  Format_Money(CStr(sum4)) & "|" & Format_Money(CStr(sum5)) & "|" & _
                  Format_Money(CStr(sum6)) & "|" & Format_Money(CStr(sum7)) & "|" & _
                  Format_Money(CStr(sum8)) & "|||" & VSP_NEW_LINE
         
         .ForceExportData = True
         .ForcePrintData = False
         
         Call .AddTable("^0|^0|^0|^0|" & formatSum, "", strprint, pcol(), "")
         
         .ForcePrintData = True
         
         Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 16)
         check = check + 1

'============================================================================
         .NewPage
         .FreeLine
         .FontSize = 14
         strprint = "การคิดค่าเสื่อมราคาสินทรัพย์|" & VSP_NEW_LINE
         Call .AddTable_MAdj("100" & VSP_NEW_LINE, strprint, pcol(), "")
         strprint = "   1. วัดที่เริ่มคิดค่าเสื่อม จะเริ่มคิดจากวันที่ในเอกสาร วันที่ตรวจรับ|" & VSP_NEW_LINE
         Call .AddTable_MAdj("100" & VSP_NEW_LINE, strprint, pcol(), "")
         strprint = "   2. คิดค่าเสื่อมราคาเป็นรายเดือน|" & VSP_NEW_LINE
         Call .AddTable_MAdj("100" & VSP_NEW_LINE, strprint, pcol(), "")
         strprint = "   3. สินทรัพย์ที่รับ ตั้งแต่วันที่ 1 ถึง 15 เริ่มคิดค่าเสื่อมตั้งแต่เดือนที่ได้รับสินทรัพย์ สินทรัพย์ที่รับตั้งแต่วันที่ 16 ถึงสิ้นเดือน เริ่มคิดค่าเสื่อมเดือนถัดไป|" & VSP_NEW_LINE
         Call .AddTable_MAdj("100" & VSP_NEW_LINE, strprint, pcol(), "")
         strprint = "   4. การคำนวณค่าเสื่อมราคาสินทรัพย์รายเดือน คือ ราคาสินทรัพย์ / (อายุการใช้งาน x 12 เดือน) โดยอายุการใช้งานตามกรมทางหลวงกำหนด|" & VSP_NEW_LINE
         Call .AddTable_MAdj("100" & VSP_NEW_LINE, strprint, pcol(), "")
         strprint = "   5. มูลค่าสินทรัพย์สุทธิ หลังจากหมดอายุการใช้งาน|" & VSP_NEW_LINE
         Call .AddTable_MAdj("100" & VSP_NEW_LINE, strprint, pcol(), "")
         strprint = "        5.1 รายการสินทรัพย์ ที่ได้รับมาก่อนปี พ.ศ. 2535 หลังจากหมดอายุการใช้งาน มูลค่าสุทธิจะต้องเหลือ 0 บาท ซึ่งมาจาก ราคาได้มา - ค่าเสื่อมสะสม = 0 บาท|" & VSP_NEW_LINE
         Call .AddTable_MAdj("100" & VSP_NEW_LINE, strprint, pcol(), "")
         strprint = "        5.2 รายการสินทรัพย์ ที่ได้รับมาตั้งแต่ปี พ.ศ. 2535 เป็นต้นไป หลังจากหมดอายุการใช้งาน มูลค่าสุทธิจะต้องเหลือ 1 บาท ซึ่งมาจาก ราคาได้มา - ค่าเสื่อมสะสม = 1 บาท|" & VSP_NEW_LINE
         Call .AddTable_MAdj("100" & VSP_NEW_LINE, strprint, pcol(), "")
         strprint = "   6. ในกรณีที่มีการจำหน่ายสินทรัพย์ที่มีมูลค่าสินทรัพย์สุทธิ ไม่เท่ากับ 0 บาท หรือ 1 บาท จะทำการคิดค่าเสื่อมถึงวันที่จำหน่าย|" & VSP_NEW_LINE
         Call .AddTable_MAdj("100" & VSP_NEW_LINE, strprint, pcol(), "")
         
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
   Dim strTmp As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strFormat As String
   Dim row As Integer
   
   With mvsp
   
      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP
   
      strTmp = "ค่าเสื่อมราคาเครื่องจักรกล ประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
      If mParam("MONTH_FROM") <> "" Then
         strTmp = strTmp & " เดือน" & LongMonthTH(mParam("MONTH_FROM"))
         If mParam("MONTH_TO") <> mParam("MONTH_FROM") Then strTmp = strTmp & " - " & LongMonthTH(mParam("MONTH_TO"))
      End If
      
      'Call .AddTable("^100|" & VSP_NEW_LINE, "", strTmp & "|" & VSP_NEW_LINE, pcol())
               
      .StartTable
      row = 1
      Call .AddTable("^15|^70|>15|" & VSP_NEW_LINE, "", "|" & strTmp & "|" & VSP_NEW_LINE, pcol())
      Call .TableCell(False, tcFontBold, row, 3)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, row, 3)
      row = row + 1

      If mParam("RENT_COND_CODE") = "Y" Then
         strTmp = "เครื่องจักรกลประเภท : เครื่องจักรให้เช่า"
      ElseIf mParam("RENT_COND_CODE") = "N" Then
         strTmp = "เครื่องจักรกลประเภท : เครื่องจักรสนับสนุน"
      Else
         strTmp = "เครื่องจักรกลประเภท : ทั้งหมด"
      End If
      If strTmp <> "" Then
         Call .AddTable("^25|^50|>25|", "", "|" & strTmp & "|วันที่พิมพ์" & GetServerUserDate(True) & VSP_NEW_LINE, pcol())
         Call .TableCell(False, tcFontBold, row, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, row, 3)
         row = row + 1
      End If

      If mOrgCode <> "" Then
         strTmp = "ศูนย์เครื่องจักรกล : [" & Format_Org(mOrgCode) & "] " & mOrgName
         Call .AddTable("^15|^70|>15|", "", "|" & strTmp & "|", pcol())
         Call .TableCell(False, tcFontBold, row, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, row, 3)
         row = row + 1
      End If

      .EndTable

      'Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
'      strTmp = "เงื่อนไข :  ปีงบประมาณ " & mParam("BUDGET_YEAR")
'      If mParam("MONTH_FROM") <> "" Then
'         strTmp = strTmp & ", เดือน " & LongMonthTH(mParam("MONTH_FROM")) & " ถึง " & LongMonthTH(mParam("MONTH_TO"))
'      End If
      
      strTmp = ""
      
      If mParam("ORG_TASK_CODE") <> "" Then
         strTmp = strTmp & IIf(strTmp <> "", ",", "") & " ประเภทงาน " & mParam("ORG_TASK_NAME")
      End If
      
      strTmp = strTmp & IIf(strTmp <> "", ",", "") & " ประเภทเงินเครื่องจักรกล " & mParam("BUDGET_EQUIP_NAME")
      
      
'      If mParam("ORG_FULLCODE_FROM") <> "" Then
'         strTmp = strTmp & IIf(strTmp <> "", ",", "") & " ศูนย์เครื่องจักรกล " & Format_Org(mParam("ORG_FULLCODE_FROM")) & " " & mParam("ORG_NAME_FROM") & _
'                         " ถึง " & Format_Org(mParam("ORG_FULLCODE_TO")) & " " & mParam("ORG_NAME_TO")
'      End If
            
      If strTmp <> "" Then
         strTmp = "เงื่อนไข : " & strTmp & "|" & VSP_NEW_LINE
      Else
         strTmp = "เงื่อนไข : ทั้งหมด"
      End If
      
      Call .AddTable("<100|" & VSP_NEW_LINE, "", strTmp, pcol())
   
      If check <= mCArray.ItemCount Then Call PrintHeader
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
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
  
         Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 16)
         
         Call mvsp.AddExportCol("ศูนย์|")
         
         strprint = "|ลำดับ|หมายเลข|หน่วย|อายุ|ทรัพย์สินยกมา|ทรัพย์สินเพิ่ม|ทรัพย์สินลด|รวมทรัพย์สิน|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ทรัพย์สินสุทธิ|วันที่ได้มา|วันที่จำหน่าย|หมายเหตุ"
         Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
         Call mvsp.AddExportCol("เครื่องจักรกล|")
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
         If mParam("MONTH_TO") = "" Then
            strprint = strprint & "ยกมา|ปี" & mParam("BUDGET_YEAR") & "|สะสม ณ|"
         Else
            strprint = strprint & "ยกมา|เดือน " & ShortMonthTH(mParam("MONTH_TO")) & "|สะสม ณ|"
         End If
         If sLast_date <> "" Then
               strprint = strprint & "ณ" & "|"
               Else: strprint = strprint & "|"
         End If
         strprint = strprint & "||"
         Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
         
         strprint = "||||ใช้งาน||||"
         If sLast_date <> "" Then
               strprint = strprint & sLast_date & "|"
               Else: strprint = strprint & "|"
         End If
         If sFirst_date <> "" Then
            strprint = strprint & sFirst_date & "||"
         Else
            strprint = strprint & "||"
         End If
         If mParam("MONTH_FROM") <> "" Then
               strprint = strprint & "เดือน " & ShortMonthTH(mParam("MONTH_FROM")) & "|"
               Else: strprint = strprint & sLast_date & "|"
         End If
         If sLast_date <> "" Then
               strprint = strprint & sLast_date & "|"
               Else: strprint = strprint & "|"
         End If
         strprint = strprint & "||"
         Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 16)

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function CalTextHeight(ByVal textFormat As String, ByVal textCal As String) As Double
    Dim pcol() As Long
    mvsp.CalcTable = VSP_CalTable(textFormat, mvsp.PageWidth - mvsp.MarginLeft - mvsp.MarginRight, pcol(), VSP_NEW_LINE) & textCal
    CalTextHeight = mvsp.TextHei
End Function
