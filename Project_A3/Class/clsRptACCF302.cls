VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCF302"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements clsReport
Private Const MODULE_NAME = "clsRptEMSF302"
Private Const SCREEN_ID = "EMSF302"
Private Const TITLE_NAME = "หนังสือรับรองการหักภาษี ณ ที่จ่าย"

Private Enum GCOL
   C_TAX_DOC_NO
   C_ORG_NAME
   C_ORG_TAX_ID
   C_ORG_ADDR_FULL
   C_ORG_ADDR_NO
   C_ORG_ADDR_MOO
   C_ORG_ADDR_BUILDING
   C_ORG_ADDR_ROAD
   C_ORG_ADDR_TUMBON
   C_ORG_ADDR_AMPHUR
   C_ORG_PRV_CODE
   C_ORG_PRV_NAME
   C_ORG_ADDR_POSTCODE
   c_req_no
   C_SAP_R3_NO
   C_REQ_DATE
   C_SUPPLIER_NAME
   C_SUPPLIER_TAX_ID
   C_SUPPLIER_ADDRESS
   C_SUPPLIER_PRV_NAME
   C_TAX_GROUP
   C_SUPPLIER_POSTCODE
   C_PAY_DATE
   C_RECEIVE_AMT
   C_TOTAL_TAX_AMT
   C_TOTAL_FINE_AMT
   C_TOTAL_RECEIVE_AMT
   C_REQ_ID
   C_REQ_PER_ID
   C_CREATE_NAME
   C_CREATE_POS
   C_STATUS
   C_RELEASE_TO
   C_COUNT
End Enum

Private Enum GCOL_DOC
   C_TAX_DOC_NO
   C_REQ_TAX_ID
   C_REF_NO
   C_REF_DATE
   C_REQ_ID
   C_REQ_PER_ID
   C_COUNT
End Enum

Private Enum GCOL_EXP
   C_TAX_DOC_NO
   C_REQ_TAX_ID
   C_EXP_NAME_ABBR
   C_REQ_ID
   C_REQ_PER_ID
   C_COUNT
End Enum

Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mCArray As CgrdArray
Private mCArrayDoc As CgrdArray
Private mCArrayExp As CgrdArray
Private mCol() As Long
Private mParam As New Collection
Private mExcel As Object

Private mIndex As Integer
Private mIndexDoc As Integer
Private mIndexExp As Integer
Private mCopy As Boolean
Private mPrintCopyOnly As String
Private mStatus As String

Private CurrentRecord As Long
Private mACCF302_REQ_ID  As Long

' ========== PROPERTY =========='


' ========== CLASS EVENT ========== '

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set mCArray = New CgrdArray
   mCArray.Init (GCOL.C_COUNT)
   
   Set mCArrayDoc = New CgrdArray
   mCArrayDoc.Init (GCOL_DOC.C_COUNT)
   
   Set mCArrayExp = New CgrdArray
   mCArrayExp.Init (GCOL_EXP.C_COUNT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Set mCArray = Nothing
   Set mCArrayDoc = Nothing
   Set mCArrayExp = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
   
   Call mParam.Add(varItem, strName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_CGridArray")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_CGridArray", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_clsReport_CGridArrayIndex")
   Err.Raise gErrhandler.LastErrNo, "PropLet_clsReport_CGridArrayIndex", gErrhandler.LastErrMsg
End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle

   Dim i As Integer
    For i = 1 To mParam.count
        mParam.Remove 1
    Next i
    
    Set mParam = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   If mExcel Is Nothing Then GoTo BEFORE_EXIT
   clsReport_ExcelPrint = ExcelPrint(errcode)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   ExcelPrint = False
   
   ExcelPrint = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   
   Set mvsp = RHS
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   If mvsp Is Nothing Then GoTo BEFORE_EXIT
   clsReport_Previews = Preview()
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
'    If mvsp Is Nothing Then GoTo BEFORE_EXIT
'   clsReport_Prints = Prints(errCode)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function


' ========== VSP EVENT ========== '

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle
   Dim strPrint As String
   Dim strFormat As String
   Dim blnFontBold As Boolean
   Dim intFontSize As Integer
   Dim tbsTableBorder As TableBorderSettings
   Dim picLeftPos As Double
   Dim picTopPos As Double
   Dim picSize As Double

   With mvsp

      If mCArray(mIndex, GCOL.C_STATUS) = "N" Then
         picSize = (.PageWidth - .MarginLeft - .MarginRight) / 4
         picLeftPos = ((.PageWidth - .MarginLeft - .MarginRight - picSize) / 2) + .MarginLeft
         picTopPos = ((.PageHeight - .MarginTop - .MarginBottom - picSize) / 4)
         Call .DrawPicture(LoadResPicture("CANCEL_RC", vbResBitmap), picLeftPos, picTopPos, picSize, picSize)
      End If
      
      If Len(mPrintCopyOnly) <> 0 Then
         picSize = (.PageWidth - .MarginLeft - .MarginRight) / 4
         picLeftPos = ((.PageWidth - .MarginLeft - .MarginRight - picSize) / 2) + .MarginLeft
         picTopPos = ((.PageHeight - .MarginTop - .MarginBottom - picSize) / 4)
         Call .DrawPicture(LoadResPicture("COPY_RC", vbResBitmap), picLeftPos, picTopPos, picSize, picSize)
      End If
      

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


' ========== FUNCTION ========== '

Public Function Preview() As Boolean
On Error GoTo ErrHandle
   
   Preview = False
   
   If Not Operate Then
      GoTo BEFORE_EXIT
   End If

   Preview = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview")
   Err.Raise gErrhandler.LastErrNo, "Preview", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   Dim strSrhOption As String
   Dim strReqID As String
   Dim strOrgID As String
   Dim strFromReqNo As String
   Dim strToReqNo As String
   
   GetData = False
   
   strServiceName = "A3_RptACCF302"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strSrhOption = mParam("SRH_OPTION")
   strOrgID = mParam("ORG_ID")
   strReqID = mParam("REQ_ID")
   strFromReqNo = mParam("FROM_REQ_NO")
   strToReqNo = mParam("TO_REQ_NO")
   mPrintCopyOnly = mParam("PRINT_COPY_ONLY")
   
   If Not SASDAddVar(gSaSc, lngSin, "SRH_OPTION", strSrhOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_ID", strReqID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_REQ_NO", strFromReqNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_REQ_NO", strToReqNo) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))

   mACCF302_REQ_ID = val(SASDGetValue(gSaSc, lngSout, "COMMON_VALUE"))

   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData

   With cls
      If Not .Init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_TAX_DOC_NO, "TAX_DOC_NO")
      Call .SetValue(GCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(GCOL.C_ORG_TAX_ID, "ORG_TAX_ID")
      Call .SetValue(GCOL.C_ORG_ADDR_NO, "ORG_ADDR_NO")
      Call .SetValue(GCOL.C_ORG_ADDR_MOO, "ORG_ADDR_MOO")
      Call .SetValue(GCOL.C_ORG_ADDR_BUILDING, "ORG_ADDR_BUILDING")
      Call .SetValue(GCOL.C_ORG_ADDR_ROAD, "ORG_ADDR_ROAD")
      Call .SetValue(GCOL.C_ORG_ADDR_TUMBON, "ORG_ADDR_TUMBON")
      Call .SetValue(GCOL.C_ORG_ADDR_AMPHUR, "ORG_ADDR_AMPHUR")
      Call .SetValue(GCOL.C_ORG_PRV_CODE, "ORG_PRV_CODE")
      Call .SetValue(GCOL.C_ORG_PRV_NAME, "ORG_PRV_NAME")
      Call .SetValue(GCOL.C_ORG_ADDR_POSTCODE, "ORG_ADDR_POSTCODE")
      Call .SetValue(GCOL.c_req_no, "REQ_NO")
      Call .SetValue(GCOL.C_SAP_R3_NO, "SAP_R3_NO")
      Call .SetValue(GCOL.C_REQ_DATE, "REQ_DATE")
      Call .SetValue(GCOL.C_SUPPLIER_NAME, "SUPPLIER_NAME")
      Call .SetValue(GCOL.C_SUPPLIER_TAX_ID, "SUPPLIER_TAX_ID")
      Call .SetValue(GCOL.C_SUPPLIER_ADDRESS, "SUPPLIER_ADDRESS")
      Call .SetValue(GCOL.C_SUPPLIER_PRV_NAME, "SUPPLIER_PRV_NAME")
      Call .SetValue(GCOL.C_TAX_GROUP, "TAX_GROUP")
      Call .SetValue(GCOL.C_SUPPLIER_POSTCODE, "SUPPLIER_POSTCODE")
      Call .SetValue(GCOL.C_PAY_DATE, "PAY_DATE")
      Call .SetValue(GCOL.C_RECEIVE_AMT, "RECEIVE_AMT")
      Call .SetValue(GCOL.C_TOTAL_TAX_AMT, "TOTAL_TAX_AMT")
      Call .SetValue(GCOL.C_TOTAL_FINE_AMT, "TOTAL_FINE_AMT")
      Call .SetValue(GCOL.C_REQ_ID, "REQ_ID")
      Call .SetValue(GCOL.C_REQ_PER_ID, "REQ_PER_ID")
      Call .SetValue(GCOL.C_CREATE_NAME, "CREATE_NAME")
      Call .SetValue(GCOL.C_CREATE_POS, "CREATE_POS")
      Call .SetValue(GCOL.C_STATUS, "STATUS")
      Call .SetValue(GCOL.C_RELEASE_TO, "RELEASE_TO")

      For i = 1 To lngRowCount
         strData(GCOL.C_TAX_DOC_NO) = .GetValue(GCOL.C_TAX_DOC_NO)
         strData(GCOL.C_ORG_NAME) = .GetValue(GCOL.C_ORG_NAME)
         strData(GCOL.C_ORG_TAX_ID) = .GetValue(GCOL.C_ORG_TAX_ID)
         strData(GCOL.C_ORG_ADDR_NO) = .GetValue(GCOL.C_ORG_ADDR_NO)
         strData(GCOL.C_ORG_ADDR_MOO) = .GetValue(GCOL.C_ORG_ADDR_MOO)
         strData(GCOL.C_ORG_ADDR_BUILDING) = .GetValue(GCOL.C_ORG_ADDR_BUILDING)
         strData(GCOL.C_ORG_ADDR_ROAD) = .GetValue(GCOL.C_ORG_ADDR_ROAD)
         strData(GCOL.C_ORG_ADDR_TUMBON) = .GetValue(GCOL.C_ORG_ADDR_TUMBON)
         strData(GCOL.C_ORG_ADDR_AMPHUR) = .GetValue(GCOL.C_ORG_ADDR_AMPHUR)
         strData(GCOL.C_ORG_PRV_CODE) = .GetValue(GCOL.C_ORG_PRV_CODE)
         strData(GCOL.C_ORG_PRV_NAME) = .GetValue(GCOL.C_ORG_PRV_NAME)
         strData(GCOL.C_ORG_ADDR_POSTCODE) = .GetValue(GCOL.C_ORG_ADDR_POSTCODE)
         strData(GCOL.C_ORG_ADDR_FULL) = AccConcatAddress(strData(GCOL.C_ORG_ADDR_NO), strData(GCOL.C_ORG_ADDR_MOO), strData(GCOL.C_ORG_ADDR_BUILDING) _
                                                                                       , strData(GCOL.C_ORG_ADDR_ROAD), strData(GCOL.C_ORG_ADDR_TUMBON), strData(GCOL.C_ORG_ADDR_AMPHUR) _
                                                                                       , strData(GCOL.C_ORG_ADDR_POSTCODE), strData(GCOL.C_ORG_PRV_CODE), strData(GCOL.C_ORG_PRV_NAME), ABBR_ADDRESS)
         strData(GCOL.c_req_no) = .GetValue(GCOL.c_req_no)
         strData(GCOL.C_SAP_R3_NO) = .GetValue(GCOL.C_SAP_R3_NO)
         strData(GCOL.C_REQ_DATE) = ThaiShortDate(.GetValue(GCOL.C_REQ_DATE))
         strData(GCOL.C_SUPPLIER_NAME) = .GetValue(GCOL.C_SUPPLIER_NAME)
         strData(GCOL.C_SUPPLIER_TAX_ID) = .GetValue(GCOL.C_SUPPLIER_TAX_ID)
         strData(GCOL.C_SUPPLIER_ADDRESS) = .GetValue(GCOL.C_SUPPLIER_ADDRESS)
         strData(GCOL.C_SUPPLIER_PRV_NAME) = .GetValue(GCOL.C_SUPPLIER_PRV_NAME)
         strData(GCOL.C_TAX_GROUP) = .GetValue(GCOL.C_TAX_GROUP)
         strData(GCOL.C_SUPPLIER_POSTCODE) = .GetValue(GCOL.C_SUPPLIER_POSTCODE)
         strData(GCOL.C_PAY_DATE) = ThaiDate(.GetValue(GCOL.C_PAY_DATE))
         strData(GCOL.C_RECEIVE_AMT) = Format_Money(.GetValue(GCOL.C_RECEIVE_AMT))
         strData(GCOL.C_TOTAL_TAX_AMT) = Format_Money(.GetValue(GCOL.C_TOTAL_TAX_AMT))
         strData(GCOL.C_TOTAL_FINE_AMT) = Format_Money(.GetValue(GCOL.C_TOTAL_FINE_AMT))
         strData(GCOL.C_TOTAL_RECEIVE_AMT) = Format_Money(CDbl(Unformat_Money(strData(GCOL.C_RECEIVE_AMT))) - CDbl(Unformat_Money(strData(GCOL.C_TOTAL_FINE_AMT))))
         strData(GCOL.C_REQ_ID) = .GetValue(GCOL.C_REQ_ID)
         strData(GCOL.C_REQ_PER_ID) = .GetValue(GCOL.C_REQ_PER_ID)
         strData(GCOL.C_CREATE_NAME) = .GetValue(GCOL.C_CREATE_NAME)
         strData(GCOL.C_CREATE_POS) = .GetValue(GCOL.C_CREATE_POS)
         strData(GCOL.C_STATUS) = .GetValue(GCOL.C_STATUS)
         strData(GCOL.C_RELEASE_TO) = .GetValue(GCOL.C_RELEASE_TO)

         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "DOC_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "DOC_COL_COUNT"))
   
   ReDim strData(GCOL_DOC.C_COUNT) As String
   Set cls = New clsPipeData

   With cls
      If Not .Init(gSaSc, ColumnPipe, lngRowCount, GCOL_DOC.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL_DOC.C_TAX_DOC_NO, "D_TAX_DOC_NO")
      Call .SetValue(GCOL_DOC.C_REQ_TAX_ID, "D_REQ_TAX_ID")
      Call .SetValue(GCOL_DOC.C_REF_NO, "D_REF_NO")
      Call .SetValue(GCOL_DOC.C_REF_DATE, "D_REF_DATE")
      Call .SetValue(GCOL_DOC.C_REQ_ID, "D_REQ_ID")
      Call .SetValue(GCOL_DOC.C_REQ_PER_ID, "D_REQ_PER_ID")

      For i = 1 To lngRowCount
         strData(GCOL_DOC.C_TAX_DOC_NO) = .GetValue(GCOL_DOC.C_TAX_DOC_NO)
         strData(GCOL_DOC.C_REQ_TAX_ID) = .GetValue(GCOL_DOC.C_REQ_TAX_ID)
         strData(GCOL_DOC.C_REF_NO) = .GetValue(GCOL_DOC.C_REF_NO)
         strData(GCOL_DOC.C_REF_DATE) = ThaiShortDate(.GetValue(GCOL_DOC.C_REF_DATE))
         strData(GCOL_DOC.C_REQ_ID) = .GetValue(GCOL_DOC.C_REQ_ID)
         strData(GCOL_DOC.C_REQ_PER_ID) = .GetValue(GCOL_DOC.C_REQ_PER_ID)
         
         If Not mCArrayDoc.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "EXPENSE_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "EXPENSE_COL_COUNT"))
   
   ReDim strData(GCOL_EXP.C_COUNT) As String
   Set cls = New clsPipeData

   With cls
      If Not .Init(gSaSc, ColumnPipe, lngRowCount, GCOL_EXP.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL_EXP.C_TAX_DOC_NO, "E_TAX_DOC_NO")
      Call .SetValue(GCOL_EXP.C_REQ_TAX_ID, "E_REQ_TAX_ID")
      Call .SetValue(GCOL_EXP.C_EXP_NAME_ABBR, "E_EXP_NAME_ABBR")
      Call .SetValue(GCOL_EXP.C_REQ_ID, "E_REQ_ID")
      Call .SetValue(GCOL_EXP.C_REQ_PER_ID, "E_REQ_PER_ID")

      For i = 1 To lngRowCount
         strData(GCOL_EXP.C_TAX_DOC_NO) = .GetValue(GCOL_EXP.C_TAX_DOC_NO)
         strData(GCOL_EXP.C_REQ_TAX_ID) = .GetValue(GCOL_EXP.C_REQ_TAX_ID)
         strData(GCOL_EXP.C_EXP_NAME_ABBR) = .GetValue(GCOL_EXP.C_EXP_NAME_ABBR)
         strData(GCOL_EXP.C_REQ_ID) = .GetValue(GCOL_EXP.C_REQ_ID)
         strData(GCOL_EXP.C_REQ_PER_ID) = .GetValue(GCOL_EXP.C_REQ_PER_ID)
         
         If Not mCArrayExp.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   GetData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate() As Boolean
On Error GoTo ErrHandle
   
   Dim strFormat As String
   Dim strPrint As String
   Dim i As Integer
   Dim dblTmpY As Double
   Dim intFontSize As Integer
   Dim strTmp As String

   Operate = False
   
   With mvsp
      If Not GetData Then
         GoTo BEFORE_EXIT
      End If
      
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = orPortrait
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      mIndex = 1
      mIndexDoc = 1
      mIndexExp = 1
      mStatus = mCArray(1, GCOL.C_STATUS)
      .StartDoc (True)
      
      Do While mIndex <= mCArray.ItemCount
         mStatus = mCArray(mIndex, GCOL.C_STATUS)
         
         strTmp = ""
         For i = mIndexExp To mCArrayExp.ItemCount
            If mCArray(mIndex, GCOL.C_REQ_PER_ID) <> mCArrayExp(i, GCOL_EXP.C_REQ_PER_ID) Then
               Exit For
            End If
            
            If i <> mIndexExp Then
               strTmp = strTmp
            End If
            
            strTmp = strTmp & IIf(Len(Trim$(strTmp)) = 0, "", ", ") & mCArrayExp(i, GCOL_EXP.C_EXP_NAME_ABBR)
            
            mIndexExp = mIndexExp + 1
         Next i
         
         If Len(mPrintCopyOnly) = 0 Then
            Call PrintReportHeader(False)
            Call PrintTableHeader
            Call PrintTableDetail(strTmp)
            mPrintCopyOnly = "Y"
            .NewPage
         End If
         Call PrintReportHeader(True)
         Call PrintTableHeader
         Call PrintTableDetail(strTmp)
                  
         If mIndex <> mCArray.ItemCount Then
            mIndex = mIndex + 1
            .NewPage
         Else
            mIndex = mIndex + 1
         End If
      Loop
      
      .EndDoc
      
   End With

   Operate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Function CombineRefSapNo(ByVal pRefNo As String, ByVal pSAP_R3_NO As String, ByVal pRefID As String) As String
On Error GoTo ErrHandle
Dim sReturnString As String
Dim tmpRefNo As String
Dim sRefNo As String
Dim i As Long
Dim blnFound As Boolean

   If pRefID >= mACCF302_REQ_ID Then
      tmpRefNo = pRefNo
   Else
      tmpRefNo = "P"

      For i = InStr(1, pRefNo, "0") To Len(pRefNo)
         If InStr(1, pRefNo, "0") = 0 Then
            tmpRefNo = pRefNo
            Exit For
         Else
            sRefNo = Mid$(pRefNo, i, 1)
            If sRefNo <> "0" Or blnFound Then
               blnFound = True
               tmpRefNo = tmpRefNo & sRefNo
            End If
         End If
      Next i
   End If

   sReturnString = "(" & tmpRefNo & ") " & pSAP_R3_NO

CombineRefSapNo = sReturnString
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CombineRefSapNo")
   Err.Raise gErrhandler.LastErrNo, "CombineRefSapNo", gErrhandler.LastErrMsg
End Function

Private Sub PrintReportHeader(Optional pCopy As Boolean = False)
On Error GoTo ErrHandle
   
   Dim strPrint As String
   Dim strFormat As String
   Dim i As Integer
   Dim lngLineCount As Long
   Dim strRetData() As String
   Dim strTmp As String
   Dim currY As Variant
   Dim pCol() As Long
   
   With mvsp
      currY = .currentY
      .currentY = 300
      strFormat = "18|^64|>10|^8|;"
      strPrint = "||เลขที่| " & mCArray(mIndex, GCOL.C_TAX_DOC_NO) & "|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mvsp, pCol(), "82|>10|^8|;", 3, 3)
      .penStyle = psSolid
      
      If pCopy Then
          mPrintCopyOnly = "Y"
         .currentY = 300
         .FontSize = G_SRH_FONTSIZETOP
         .FontBold = True
         strFormat = "18|^64|>10|^8|;"
         strPrint = "|" & IIf(pCopy, "สำเนา", "") & "|||;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         .FontBold = False
      End If

      .currentY = currY
      strFormat = "^100|;"
      strPrint = "หนังสือรับรองการหักภาษี ณ ที่จ่าย|;"
      .StartTable
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call .TableCell(True, tcFontBold, 1, 1)
      Call .TableCell(16, tcFontSize, 1, 1)
      .EndTable
      
      .FreeLine
      .FreeLine
      
      .FontSize = 14
      
      strFormat = "<100|;"
      strPrint = "ผู้มีหน้าที่หักภาษี ณ ที่จ่าย :|;"
      .StartTable
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call .TableCell(True, tcFontBold, 1, 1)
      .EndTable
      
      strFormat = "<50|<50;"
      strPrint = "ส่วนราชการ  " & mCArray(mIndex, GCOL.C_ORG_NAME) & "|เลขประจำตัวผู้เสียภาษีอากร  " & mCArray(mIndex, GCOL.C_ORG_TAX_ID) & ";"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = "<100|;"
      strPrint = "ที่อยู่  " & mCArray(mIndex, GCOL.C_ORG_ADDR_FULL) & "|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
   
      lngLineCount = 0
      strFormat = "<100|;"
      strPrint = Space$(13) & "ขอรับรองว่า ได้หักภาษี ณ ที่จ่าย ตามเอกสารขอเบิกเงิน  เลขที่ " & CombineRefSapNo(mCArray(mIndex, GCOL.c_req_no), mCArray(mIndex, GCOL.C_SAP_R3_NO), mCArray(mIndex, GCOL.C_REQ_ID)) & "  ลงวันที่ " & mCArray(mIndex, GCOL.C_REQ_DATE) & "|;"
      Call .AddTable(strFormat, "", strPrint, mCol)

      strFormat = "<15|<35|<50|;"
      For i = mIndexDoc To mCArrayDoc.ItemCount
         If mCArray(mIndex, GCOL.C_REQ_PER_ID) <> mCArrayDoc(i, GCOL_DOC.C_REQ_PER_ID) Then
            Exit For
         End If
         
         If i = mIndexDoc Then
            strPrint = "ตามสัญญาเลขที่|"
         Else
            strPrint = "|"
         End If
         
         strPrint = strPrint & mCArrayDoc(i, GCOL_DOC.C_REF_NO) & "|ลงวันที่ " & mCArrayDoc(i, GCOL_DOC.C_REF_DATE) & "|;"
         
         Call .AddTable(strFormat, "", strPrint, mCol)
      Next i
      
'      mIndexDoc = mIndexDoc + (i - mIndexDoc)
      
      strFormat = "<50|<50;"
      strPrint = "ผู้ถูกหักภาษี ณ ที่จ่าย :|*เลขที่บัตรประชาชน;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strPrint = "ชื่อ " & mCArray(mIndex, GCOL.C_SUPPLIER_NAME) & "|เลขประจำตัวผู้เสียภาษีอากร  " & mCArray(mIndex, GCOL.C_SUPPLIER_TAX_ID) & ";"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = "<100|;"
      strPrint = "ที่อยู่  " & mCArray(mIndex, GCOL.C_SUPPLIER_ADDRESS) & " " & mCArray(mIndex, GCOL.C_SUPPLIER_PRV_NAME) & " " & mCArray(mIndex, GCOL.C_SUPPLIER_POSTCODE) & "|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strPrint = Space$(10) & "ซึ่งได้โอนสิทธิเรียกร้องในเงินดังกล่าวให้แก่ " & mCArray(mIndex, GCOL.C_RELEASE_TO) & "|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .FreeLine
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReportHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintReportHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTableHeader()
On Error GoTo ErrHandle
   
   Dim strPrint As String
   Dim strFormat As String
   
   With mvsp
      
      .TableBorder = tbAll
      
      strFormat = "^30|^20|^14|^18|^18;"
      strPrint = "ประเภทภาษี|ประเภทเงินได้ที่จ่าย|วันเดือนปีที่จ่าย|จำนวนเงินที่ได้|ภาษี;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .TableBorder = tbNone
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTableHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintTableHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTableDetail(ByVal pExpDesc As String)
On Error GoTo ErrHandle
   
   Dim strFormat As String
   Dim strPrint As String
   Dim strTmp As String
   Dim i As Integer
   
   With mvsp
      
      .TableBorder = tbAll
      .FontSize = 14
      
      strFormat = "<30|<20|^14|>18|>18;"
      
'      strTmp = ""
'      For i = mIndexExp To mCArrayExp.ItemCount
'         If mCArray(mIndex, GCOL.C_REQ_PER_ID) <> mCArrayExp(i, GCOL_EXP.C_REQ_PER_ID) Then
'            Exit For
'         End If
'
'         If i <> mIndexExp Then
'            strTmp = strTmp & ", "
'         End If
'
'         strTmp = strTmp & mCArrayExp(i, GCOL_EXP.C_EXP_NAME_ABBR)
'
'         mIndexExp = mIndexExp + 1
'      Next i
      
      If mCArray(mIndex, GCOL.C_TAX_GROUP) <> "1" Then
         strPrint = "ภาษีเงินได้นิติบุคคล|" & pExpDesc & "|" & mCArray(mIndex, GCOL.C_PAY_DATE) & "|" & mCArray(mIndex, GCOL.C_RECEIVE_AMT) & "|" & mCArray(mIndex, GCOL.C_TOTAL_TAX_AMT) & ";"
      Else
         strPrint = "ภาษีเงินได้นิติบุคคล||||;"
      End If
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      If mCArray(mIndex, GCOL.C_TAX_GROUP) = "1" Then
         strPrint = "ภาษีเงินได้บุคคลธรรมดา|" & pExpDesc & "|" & mCArray(mIndex, GCOL.C_PAY_DATE) & "|" & mCArray(mIndex, GCOL.C_RECEIVE_AMT) & "|" & mCArray(mIndex, GCOL.C_TOTAL_TAX_AMT) & ";"
      Else
         strPrint = "ภาษีเงินได้บุคคลธรรมดา||||;"
      End If
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strPrint = "ค่าปรับ|||" & mCArray(mIndex, GCOL.C_TOTAL_FINE_AMT) & "|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = ">64|>18|>18;"
      strPrint = "รวม|" & mCArray(mIndex, GCOL.C_RECEIVE_AMT) & "|" & mCArray(mIndex, GCOL.C_TOTAL_TAX_AMT) & "|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .TableBorder = tbNone
      
      
      .FreeLine
      
      strFormat = "<100|;"
      strPrint = "เงินภาษี  -" & ConvertBathtoString(CDbl(Unformat_Money(mCArray(mIndex, GCOL.C_TOTAL_TAX_AMT)))) & "-|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = ">60|^35|<5;"
      strPrint = "(ลงชื่อ)||;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mvsp, strFormat, 2, 75)
      strPrint = "(|" & "                                                           " & "|);"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mvsp, strFormat, 2, 75)
      strPrint = "ตำแหน่ง|" & "                                                           " & "|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mvsp, strFormat, 2, 75)
      
      .FreeLine
      
      .FontSize = G_FONTSIZEDETAIL
      strFormat = "<100|;"
      strPrint = "หมายเหตุ|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      strPrint = "1.  กรอกเลขที่เอกสารที่ได้จากการขอเบิกเงินจากคลังในระบบการบริหารการเงินการคลังภาครัฐด้วยระบบอิเล็กทรอนิกส์ (GFMIS)|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      strPrint = "2.  กรอกข้อมูลกรณีการโอนสิทธิเรียกร้องในการรับเงิน|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      strPrint = "* ให้กรอกเลขประจำตัวประชาชน  กรณีผู้ถูกหักภาษี ณ ที่จ่ายเป็นบุคคลธรรมดา ที่จดทะเบียนภาษีมูลค่าเพิ่ม|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTableDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintTableDetail", gErrhandler.LastErrMsg
End Sub

'Private Sub PrintReportFooter()
'On Error GoTo ErrHandle
'
'   Dim strFormat  As String
'   Dim strprint As String
'
'   With mvsp
'
'      .FreeLine
'
'      strFormat = "<100|;"
'      strprint = "เงินภาษี  -" & ConvertBathtoString(CDbl(Unformat_Money(mCArray(mIndex - 1, GCOL.C_TOTAL_TAX_AMT)))) & "-|;"
'      Call .AddTable(strFormat, "", strprint, mCol)
'
'      strFormat = ">60|^35|<5;"
'      strprint = "(ลงชื่อ)||;"
'      Call .AddTable(strFormat, "", strprint, mCol)
'      Call DrawDotUnderLine(mvsp, strFormat, 2, 75)
'      strprint = "(|" & mCArray(mIndex - 1, GCOL.C_CREATE_NAME) & "|);"
'      Call .AddTable(strFormat, "", strprint, mCol)
'      Call DrawDotUnderLine(mvsp, strFormat, 2, 75)
'      strprint = "ตำแหน่ง|" & mCArray(mIndex - 1, GCOL.C_CREATE_POS) & "|;"
'      Call .AddTable(strFormat, "", strprint, mCol)
'      Call DrawDotUnderLine(mvsp, strFormat, 2, 75)
'
'      .FreeLine
'
'      strFormat = "<100|;"
'      strprint = "หมายเหตุ|;"
'      Call .AddTable(strFormat, "", strprint, mCol)
'      strprint = "1.  กรอกเลขที่เอกสารที่ได้จากการขอเบิกเงินจากคลังในระบบการบริหารการเงินการคลังภาครัฐด้วยระบบอิเล็กทรอนิกส์ (GFMIS)|;"
'      Call .AddTable(strFormat, "", strprint, mCol)
'      strprint = "2.  กรอกข้อมูลกรณีการโอนสิทธิเรียกร้องในการรับเงิน|;"
'      Call .AddTable(strFormat, "", strprint, mCol)
'      strprint = "* ให้กรอกเลขประจำตัวประชาชน  กรณีผู้ถูกหักภาษี ณ ที่จ่ายเป็นบุคคลธรรมดา ที่จดทะเบียนภาษีมูลค่าเพิ่ม|;"
'      Call .AddTable(strFormat, "", strprint, mCol)
'
'   End With
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "PrintReportFooter")
'   Err.Raise gErrhandler.LastErrNo, "PrintReportFooter", gErrhandler.LastErrMsg
'End Sub


'Private Sub OnMvspNewPage()
'On Error GoTo ErrHandle
' Dim TextAlign As TextAlignSettings
'   Dim blnFItalic As Boolean
'   Dim blnFUnderLine As Boolean
'   Dim blnFBold As Boolean
'   Dim intFSize As Integer
'   Dim tblBorder As TableBorderSettings
'   Dim strBudget As String
'   Dim strDate As String
'   Dim pcol() As Long
'   Dim strFormat As String
'   Dim picLeftPos As Double
'   Dim picTopPos As Double
'   Dim picSize As Double
'   Dim HEAD_FORMAT As String
'   With mvsp
'
'      blnFBold = .FontBold
'      intFSize = .FontSize
'      tblBorder = .TableBorder
'
'      If Not mblnNewPage Then Exit Sub
'
'      ' ======= Default Report Head  ================
'
'      picSize = (.PageWidth - .MarginLeft - .MarginRight) / 4
'      picLeftPos = ((.PageWidth - .MarginLeft - .MarginRight - picSize) / 2) + .MarginLeft
'      picTopPos = ((.PageHeight - .MarginTop - .MarginBottom - picSize) / 2) + 200
'      If Len(mPrintCopyOnly) <> 0 Then
'         Call .DrawPicture(LoadResPicture("COPY_RC", vbResBitmap), picLeftPos, picTopPos, picSize, picSize)
'      ElseIf mStatus = "N" Then
'         Call .DrawPicture(LoadResPicture("CANCEL_RC", vbResBitmap), picLeftPos, picTopPos, picSize, picSize)
'      End If
'
'      .TableBorder = tbNone
'
'      .FontName = G_FONTNAMETOP
'      .FontSize = G_FONTSIZETOP + 2
'      .FontBold = G_FONTBOLDTOP
'
'      HEAD_FORMAT = ">1|^98|<1;"
'      .FontSize = 20
'      mStartY = .currentY
'      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight + 200, .currentY)
'      .FontSize = G_FONTSIZEHEADER
'      .FreeLine
'      .FontSize = 20
'     If Len(mPrintCopyOnly) <> 0 Then
'         Call .AddTable(HEAD_FORMAT, "", "|" & RECIEPT_COPY & "|", pcol())
'      Else
'         .FreeLine
'      End If
''
''      Call .AddTable(HEAD_FORMAT, "", "|" & EF_HEADER & "|", pcol())
''      .FreeLine
'
''      Call mvsp.DrawPicture(LoadResPicture("KRUT", vbResBitmap), 5175, .currentY, 1400, 1700)
''
''
''      .FontSize = 12
''      Call .AddTable(">100|", "", "กรมทางหลวง|", pcol())
''      Call .AddTable(">100|", "", "ง. 2 - 44|", pcol())
''
''      Call .FreeLine
''      Call .FreeLine
''      Call .FreeLine
''      Call .FreeLine
''
''      .FontSize = 30
''      Call .AddTable(HEAD_FORMAT, "", "|ใบเสร็จรับเงิน|", pcol())
''
''      .FontSize = 14
''      .StartTable
''         Call .AddTable("<5|<6|^10|>59|^20;", "", "|เล่มที่|" & mParam("BUDGET_YEAR") & "|เลขที่|" & mF2096Data.rcpNO, pcol())
''         Call .TableCell(False, tcFontBold, 1, 3)
''         Call .TableCell(False, tcFontBold, 1, 5)
''      .EndTable
''
''      Call DrawDotLine(mvsp, "<5|<6|<10|>59|^20;", 3, 3)
''      Call DrawDotLine(mvsp, "<5|<6|<10|>59|^20;", 5, 5)
''
''      If StrToDbl(mF2096Data.rcpVatAmt) > 0 Then
''         .StartTable
''            Call .AddTable(">80|^20;", "", "เลขประจำตัวผู้เสียภาษี|" & Format_TaxId(mF2096Data.orgTaxId), pcol())
''            Call .TableCell(False, tcFontBold, 1, 2)
''         .EndTable
''      End If
''
''      Call DrawDotLine(mvsp, ">80|^20;", 2, 2)
''
''      .TableBorder = tblBorder
''      .FontSize = intFSize
''      .FontBold = blnFBold
'
'
'   End With
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "OnMvspNewPage")
'   Err.Raise gErrhandler.LastErrNo, "OnMvspNewPage", gErrhandler.LastErrMsg
'End Sub
'
'Private Sub mVSP_NewPage()
'On Error GoTo ErrHandle
'
'   Call OnMvspNewPage
'
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
'   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
'End Sub
