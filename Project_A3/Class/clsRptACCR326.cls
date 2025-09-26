VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR326"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR326"
Private Const SCREEN_ID = "ACCR326"
Private Const TITLE_NAME = "ทะเบียนคุมฎีกาเบิกจ่าย"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String

Private mCArray_Data As CgrdArray
Private mCArray_BG As CgrdArray
Private mCArray_BR As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long


Private Enum COL_DATA
   C_REQ_ID = 0
   C_REQ_NO
   C_REQ_TYPE
   C_REQ_TYPE_DESC
   C_LOADED_DATE
   C_SAP_R3_NO
   C_GFMIS_ACC_CODE
   C_ACC_CODE
   C_DEBIT_AMT
   C_EXP_NAME
   C_TOTAL_EXC_VAT_AMT
   C_TOTAL_TAX_AMT
   C_TOTAL_REQ_AMT
   C_REF_DOC_NO
   C_REF_DOC_DATE
   C_TRANSFERRED_DATE
   C_REQ_NAME
   C_TAX_DOC_NO
   C_TOTAL_FINE_AMT
   C_PAY_SAP_R3_NO
   C_CHEQUE_NO
   C_CHEQUE_DATE
   C_PAY_DATE
   C_SELLER_RECEIPT_NO
   COUNT_DATA
End Enum

Private Enum COL_BR
   C_REQ_TYPE = 0
   C_TOTAL_AMT
   count
End Enum

Private Enum COL_BG
   C_GFMIS_ACC_CODE = 0
   C_TOTAL_AMT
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
   Set mCArray_Data = Nothing
   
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
   
   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "^1|^2|^5|^5|^5|^5|^5|^5|^5|^5|^5|^5|^0|^5|^5|^5|^5|^5|^5|^5|^4|^3;"
   COLUMN_FORMAT2 = "^1|^2|^5|^5|^5|^5|^5|^5|^5|^5|^5|^3|^2|^5|^5|^5|^5|^5|^5|^5|^4|^3;"
   DETAIL_FORMAT = "^1|^2|^5|^5|^5|^5|^5|>5|>5|>5|>5|^3|^2|^5|^5|^5|^5|^5|^5|^5|<4|<3;"
   
   Call GetData(errcode)
     
   If errcode = RET_OK Or errcode = RET_DATA_NOT_FOUND Then
      Call PrintHeader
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
   'Prints = Operate(False, errCode)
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
Dim cls As clsPipeData
Dim Rowcount As Long
Dim from_date As String
Dim to_date As String

GetData = False
   
   Set mCArray_Data = New CgrdArray
   Set mCArray_BG = New CgrdArray
   Set mCArray_BR = New CgrdArray

   Call mCArray_Data.Init(COL_DATA.COUNT_DATA)
   Call mCArray_BG.Init(COL_BG.count)
   Call mCArray_BR.Init(COL_BR.count)
   
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_MONTH", mParam("MONTH")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_MONTH", mParam("MONTH")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A3_RptACCR326", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT) Then GoTo BEFORE_EXIT
  
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL_DATA.COUNT_DATA, rcode)

   ReDim pData(0 To COL_DATA.COUNT_DATA) As String
   For i = 0 To Rowcount - 1
   
      Call cls.SetValue(COL_DATA.C_REQ_ID, "REQ_ID")
      Call cls.SetValue(COL_DATA.C_REQ_TYPE, "REQ_TYPE")
      Call cls.SetValue(COL_DATA.C_REQ_NO, "REQ_NO")
      Call cls.SetValue(COL_DATA.C_LOADED_DATE, "LOADED_DATE")
      Call cls.SetValue(COL_DATA.C_SAP_R3_NO, "SAP_R3_NO")
      Call cls.SetValue(COL_DATA.C_GFMIS_ACC_CODE, "GFMIS_ACC_CODE")
      Call cls.SetValue(COL_DATA.C_ACC_CODE, "ACC_CODE")
      Call cls.SetValue(COL_DATA.C_DEBIT_AMT, "DEBIT_AMT")
      Call cls.SetValue(COL_DATA.C_EXP_NAME, "EXP_NAME")
      Call cls.SetValue(COL_DATA.C_TOTAL_EXC_VAT_AMT, "TOTAL_EXC_VAT_AMT")
      Call cls.SetValue(COL_DATA.C_TOTAL_TAX_AMT, "TOTAL_TAX_AMT")
      Call cls.SetValue(COL_DATA.C_TOTAL_REQ_AMT, "TOTAL_REQ_AMT")
      Call cls.SetValue(COL_DATA.C_REF_DOC_NO, "REF_DOC_NO")
      Call cls.SetValue(COL_DATA.C_REF_DOC_DATE, "REF_DOC_DATE")
      Call cls.SetValue(COL_DATA.C_TRANSFERRED_DATE, "TRANSFERRED_DATE")
      Call cls.SetValue(COL_DATA.C_REQ_NAME, "REQ_NAME")
      Call cls.SetValue(COL_DATA.C_TAX_DOC_NO, "TAX_DOC_NO")
      Call cls.SetValue(COL_DATA.C_TOTAL_FINE_AMT, "TOTAL_FINE_AMT")

      Call cls.SetValue(COL_DATA.C_PAY_SAP_R3_NO, "PAY_SAP_R3_NO")
      Call cls.SetValue(COL_DATA.C_CHEQUE_NO, "CHEQUE_NO")
      Call cls.SetValue(COL_DATA.C_CHEQUE_DATE, "CHEQUE_DATE")
      Call cls.SetValue(COL_DATA.C_PAY_DATE, "PAY_DATE")
      Call cls.SetValue(COL_DATA.C_SELLER_RECEIPT_NO, "SELLER_RECEIPT_NO")

      pData(COL_DATA.C_REQ_ID) = cls.GetValue(COL_DATA.C_REQ_ID)
      pData(COL_DATA.C_REQ_TYPE) = cls.GetValue(COL_DATA.C_REQ_TYPE)
      If pData(COL_DATA.C_REQ_TYPE) = REQUEST_TYPE_1 Then
         pData(COL_DATA.C_REQ_TYPE_DESC) = "ตรง"
      Else
         pData(COL_DATA.C_REQ_TYPE_DESC) = "ผ่าน"
      End If
      pData(COL_DATA.C_REQ_NO) = cls.GetValue(COL_DATA.C_REQ_NO)
      pData(COL_DATA.C_LOADED_DATE) = UserDate(cls.GetValue(COL_DATA.C_LOADED_DATE), True, True)
      pData(COL_DATA.C_SAP_R3_NO) = cls.GetValue(COL_DATA.C_SAP_R3_NO)
      pData(COL_DATA.C_GFMIS_ACC_CODE) = cls.GetValue(COL_DATA.C_GFMIS_ACC_CODE)
      pData(COL_DATA.C_ACC_CODE) = cls.GetValue(COL_DATA.C_ACC_CODE)
      pData(COL_DATA.C_EXP_NAME) = cls.GetValue(COL_DATA.C_EXP_NAME)
      pData(COL_DATA.C_DEBIT_AMT) = Format_Money(cls.GetValue(COL_DATA.C_DEBIT_AMT))
      pData(COL_DATA.C_TOTAL_EXC_VAT_AMT) = Format_Money(cls.GetValue(COL_DATA.C_TOTAL_EXC_VAT_AMT))
      pData(COL_DATA.C_TOTAL_TAX_AMT) = Format_Money(cls.GetValue(COL_DATA.C_TOTAL_TAX_AMT))
      pData(COL_DATA.C_TOTAL_REQ_AMT) = Format_Money(cls.GetValue(COL_DATA.C_TOTAL_REQ_AMT))
      pData(COL_DATA.C_REF_DOC_NO) = cls.GetValue(COL_DATA.C_REF_DOC_NO)
      pData(COL_DATA.C_REF_DOC_DATE) = UserDate(cls.GetValue(COL_DATA.C_REF_DOC_DATE), True, True)
      pData(COL_DATA.C_TRANSFERRED_DATE) = UserDate(cls.GetValue(COL_DATA.C_TRANSFERRED_DATE), True, True)
      pData(COL_DATA.C_REQ_NAME) = cls.GetValue(COL_DATA.C_REQ_NAME)
      pData(COL_DATA.C_TAX_DOC_NO) = cls.GetValue(COL_DATA.C_TAX_DOC_NO)
      pData(COL_DATA.C_TOTAL_FINE_AMT) = Format_Money(cls.GetValue(COL_DATA.C_TOTAL_FINE_AMT))

      pData(COL_DATA.C_PAY_SAP_R3_NO) = cls.GetValue(COL_DATA.C_PAY_SAP_R3_NO)
      pData(COL_DATA.C_CHEQUE_NO) = cls.GetValue(COL_DATA.C_CHEQUE_NO)
      pData(COL_DATA.C_CHEQUE_DATE) = UserDate(cls.GetValue(COL_DATA.C_CHEQUE_DATE), True, True)
      pData(COL_DATA.C_PAY_DATE) = UserDate(cls.GetValue(COL_DATA.C_PAY_DATE), True, True)
      pData(COL_DATA.C_SELLER_RECEIPT_NO) = cls.GetValue(COL_DATA.C_SELLER_RECEIPT_NO)

      mCArray_Data.Add pData
      
   Next i

   Rowcount = val(SASDGetValue(gSaSc, rcode, "BG_ROW_COUNT"))
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL_BG.count, rcode)
   
   ReDim pData(0 To COL_BG.count) As String
   For i = 0 To Rowcount - 1
      Call cls.SetValue(COL_BG.C_GFMIS_ACC_CODE, "BG_GFMIS_ACC_CODE")
      Call cls.SetValue(COL_BG.C_TOTAL_AMT, "BG_TOTAL_AMT")
      
      pData(COL_BG.C_GFMIS_ACC_CODE) = cls.GetValue(COL_BG.C_GFMIS_ACC_CODE)
      pData(COL_BG.C_TOTAL_AMT) = Format_Money(cls.GetValue(COL_BG.C_TOTAL_AMT))
      
      mCArray_BG.Add pData
   Next i

   Rowcount = val(SASDGetValue(gSaSc, rcode, "BR_ROW_COUNT"))
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL_BR.count, rcode)
   
   ReDim pData(0 To COL_BG.count) As String
   For i = 0 To Rowcount - 1
      Call cls.SetValue(COL_BR.C_REQ_TYPE, "BR_GFMIS_ACC_CODE")
      Call cls.SetValue(COL_BR.C_TOTAL_AMT, "BR_TOTAL_AMT")
      
      pData(COL_BR.C_REQ_TYPE) = cls.GetValue(COL_BR.C_REQ_TYPE)
      pData(COL_BR.C_TOTAL_AMT) = Format_Money(cls.GetValue(COL_BR.C_TOTAL_AMT))

      mCArray_BR.Add pData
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

   Dim i As Long
   Dim strPrint As String
   Dim pCol() As Long
   Dim oldReq As String
   Dim seqNo As Integer
   Dim newReqNO As Boolean
   Dim sumTotalDocAmt As Double
   Dim sumTotalReqAmt As Double
   Dim sumTotalExcVatAmt As Double
   Dim sumTotalTaxAmt As Double
   Dim sumTotalFineAmt As Double
   Dim sumTotalByReqType As Double
   Dim sumTotalByGFMISAccCode As Double

   With mvsp
    .Orientation = C_ORIENTATION
    .MarginTop = G_MARGINTOP
    .MarginBottom = G_MARGINBOTTOM
    .MarginLeft = G_MARGINLEFT
    .MarginRight = G_MARGINRIGHT
    
    m_PWidth = mvsp.PageWidth
    m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
    
   '      iHeader = 1
    
   '/////////////////////////////////StartDoc//////////////////////////////////////
   .StartDoc (True)
      
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   .TableBorder = tbAll
   seqNo = 0
   sumTotalDocAmt = 0
   sumTotalReqAmt = 0
   sumTotalExcVatAmt = 0
   sumTotalTaxAmt = 0
   sumTotalFineAmt = 0

   newReqNO = False
   For i = 1 To mCArray_Data.ItemCount
        
      .TableBorder = tbAll
      .FontBold = G_FONTBOLDDETAIL
        
      If oldReq <> mCArray_Data(i, COL_DATA.C_REQ_ID) Then
         oldReq = mCArray_Data(i, COL_DATA.C_REQ_ID)
         seqNo = seqNo + 1
         newReqNO = True
      
         sumTotalReqAmt = sumTotalReqAmt + val(Unformat_Money(mCArray_Data(i, COL_DATA.C_TOTAL_REQ_AMT)))
         sumTotalExcVatAmt = sumTotalExcVatAmt + val(Unformat_Money(mCArray_Data(i, COL_DATA.C_TOTAL_EXC_VAT_AMT)))
         sumTotalTaxAmt = sumTotalTaxAmt + val(Unformat_Money(mCArray_Data(i, COL_DATA.C_TOTAL_TAX_AMT)))
         sumTotalFineAmt = sumTotalFineAmt + val(Unformat_Money(mCArray_Data(i, COL_DATA.C_TOTAL_FINE_AMT)))
      Else
         newReqNO = False
      End If
      sumTotalDocAmt = sumTotalDocAmt + val(Unformat_Money(mCArray_Data(i, COL_DATA.C_DEBIT_AMT)))
      
      strPrint = IIf(newReqNO, seqNo, "") & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_REQ_TYPE_DESC), "") & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_REQ_NO), "") & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_LOADED_DATE), "") & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_SAP_R3_NO), "") & "|" & _
                  mCArray_Data(i, COL_DATA.C_GFMIS_ACC_CODE) & "|" & mCArray_Data(i, COL_DATA.C_ACC_CODE) & "|" & _
                  mCArray_Data(i, COL_DATA.C_DEBIT_AMT) & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_TOTAL_EXC_VAT_AMT), "") & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_TOTAL_TAX_AMT), "") & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_TOTAL_FINE_AMT), "") & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_TOTAL_REQ_AMT), "") & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_REF_DOC_NO), "") & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_REF_DOC_DATE), "") & "|" & _
                  IIf(newReqNO, _
                              IIf(mCArray_Data(i, COL_DATA.C_REQ_TYPE) = REQUEST_TYPE_1, "", mCArray_Data(i, COL_DATA.C_TRANSFERRED_DATE)), "") & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_PAY_SAP_R3_NO), "") & "|" & _
                  mCArray_Data(i, COL_DATA.C_CHEQUE_NO) & "|" & _
                  IIf(mCArray_Data(i, COL_DATA.C_REQ_TYPE) = REQUEST_TYPE_1, _
                              IIf(newReqNO, mCArray_Data(i, COL_DATA.C_TRANSFERRED_DATE), ""), _
                              mCArray_Data(i, COL_DATA.C_CHEQUE_DATE)) & "|" & _
                  IIf(mCArray_Data(i, COL_DATA.C_REQ_TYPE) = REQUEST_TYPE_1, "", mCArray_Data(i, COL_DATA.C_PAY_DATE)) & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_SELLER_RECEIPT_NO), "") & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_TAX_DOC_NO), "") & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_EXP_NAME), "") & "|" & _
                  IIf(newReqNO, mCArray_Data(i, COL_DATA.C_REQ_NAME), "") & ";"
        
      Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
        
   Next i
      
      
   strPrint = "|||||รวมทั้งสิ้น||" & _
               Format_Number(sumTotalDocAmt) & "|" & _
               Format_Number(sumTotalExcVatAmt) & "|" & _
               Format_Number(sumTotalTaxAmt) & "|" & _
               Format_Number(sumTotalFineAmt) & "|" & _
               Format_Number(sumTotalReqAmt) & "|" & _
               "||||||||||;"
        
   Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
      
      
   .FreeLine
   .FreeLine
   
   strPrint = "|||||ตรง||" & _
               IIf(mCArray_BR.ItemCount = 2, mCArray_BR(1, COL_BR.C_TOTAL_AMT), "") & "|" & _
               "||||||||||||||;"
        
   Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
      
   strPrint = "|||||ผ่าน||" & _
               IIf(mCArray_BR.ItemCount = 1, mCArray_BR(1, COL_BR.C_TOTAL_AMT), mCArray_BR(2, COL_BR.C_TOTAL_AMT)) & "|" & _
               "||||||||||||||;"
        
   Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
   
   For i = 1 To mCArray_BR.ItemCount
      sumTotalByReqType = sumTotalByReqType + val(Unformat_Money(mCArray_BR(i, COL_BR.C_TOTAL_AMT)))
   Next i
   strPrint = "|||||รวม||" & _
               Format_Number(sumTotalByReqType) & "|" & _
               "||||||||||||||;"
        
   Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
   
   
   
   .FreeLine
   .FreeLine
      
   sumTotalByGFMISAccCode = 0
   For i = 1 To mCArray_BG.ItemCount
      strPrint = "|||||" & mCArray_BG(i, COL_BG.C_GFMIS_ACC_CODE) & "||" & _
                  mCArray_BG(i, COL_BR.C_TOTAL_AMT) & "|" & _
                  "||||||||||||||;"
           
      Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
      
      sumTotalByGFMISAccCode = sumTotalByGFMISAccCode + val(Unformat_Money(mCArray_BG(i, COL_BG.C_TOTAL_AMT)))
   Next i
   strPrint = "|||||รวม||" & _
               Format_Number(sumTotalByGFMISAccCode) & "|" & _
               "||||||||||||||;"
        
   Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
      
   .EndDoc
    
   Call PrintOverlayPageNo(mvsp)
    
   End With

      
   '///////////////////////////////  EndDoc  ///////////////////////////////////


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle

   Dim pCol() As Long
   Dim tbdTemp As TableBorderSettings
   Dim fbTemp As Boolean
   Dim strPrint  As String
   Dim sTableHead As String
   Dim strParam As String
   
   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   
   With mvsp
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP
    
      Call .AddTable("^100|;", "", TITLE_NAME & " เดือน " & LongMonthTH(mParam("MONTH")) & " " & mParam("BUDGET_YEAR") & "|;", pCol())
      
      .StartTable
      Call .AddTable(">100|;", "", "วันที่พิมพ์ : " & GetServerUserDate(True) & "|;", pCol())
      Call .TableCell(False, tcFontBold, 1, 1)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 1)
      .EndTable
      
      Call .FreeLine

      strParam = "เงื่อนไข :  " & "หน่วยงาน " & mParam("ORG_NAME") & "  ปีงบประมาณ " & mParam("BUDGET_YEAR") & "  เดือน " & LongMonthTH(mParam("MONTH")) & "|;"
      Call .AddTable("<100|;", "", strParam, pCol())

      Call .FreeLine
      
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      tbdTemp = .TableBorder
      fbTemp = .FontBold
'      i = iHeader
      
      .FontBold = True
      .TableBorder = tbAll
      .StartTable
      
      strPrint = "ลำดับ|จ่ายตรง|เลขที่|วันที่บันทึก|เลขที่|รหัสบัญชี|รหัส|จำนวนเงิน|ฐานภาษี|ภาษี|ค่าปรับ|จำนวนเงิน|ใบสำคัญ||วันที่กรมบัญชีกลางส่ง|เลขที่|เลขที่|วันที่จ่ายตรง|วันที่เซ็นรับเช็ค|เลขที่|เลขที่ใบ|หมายเหตุ|บริษัท/หจก.;"
      Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
      strPrint = "ที่|จ่ายผ่าน|อ้างอิง|เบิกเงินในระบบ|เอกสาร|GFMIS|บัญชี|ขอเบิก||||ที่ขอรับ|เลขที่|วันที่|เข้าบัญชีกระแสรายวัน GF|เอกสาร|เช็ค|หรือวันที่ลงในเช็ค||ใบเสร็จ|รับรอง||;"
      Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
      strPrint = "|หน่วย|||ตั้งเบิก||เงิน||||||||(จ่ายผ่านหน่วยงาน)|จ่ายเงิน||(จ่ายผ่านหน่วยงาน)||รับเงิน|ภาษี||;"
      Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
      strPrint = "|งาน|||(ขบ03)||ทุนฯ|||||||||(ขจ05)|||||||;"
      Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pCol(), "")
      
      .EndTable
      .TableBorder = tbdTemp
      .FontBold = fbTemp
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

