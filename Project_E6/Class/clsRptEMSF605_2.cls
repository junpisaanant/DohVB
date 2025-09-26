VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF605_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'GFMIS

Option Explicit

Option Base 1
Implements ClsReport
Private Const MODULE_NAME = "clsRptEMSF605_2"   '"พ. 1-20"
Private Const SCREEN_ID = "EMSF605"
Private Const TITLE_NAME = "กรมทางหลวง"
Private Const TITLE_NAME2 = "ใบสั่งซื้อ/จ้าง/เช่า"
Private Const C_ORIENTATION = orPortrait

Private Const C_HEAD_FILE_FORMAT As String = "^1|^98|^1" & VSP_NEW_LINE
Private Const COLUMN_FORMAT As String = "^8|^20|^30|^10|^10|^10|^12" & VSP_NEW_LINE
Private Const COLUMN_FORMAT1 As String = ">88|>12" & VSP_NEW_LINE
Private Const COLUMN_FORMAT2 As String = "<8|<80|>12" & VSP_NEW_LINE
Private Const COLUMN_FORMAT3 As String = "^58|^42" & VSP_NEW_LINE
Private Const DETAIL_FORMAT As String = "^8|<20|<30|>10|<10|>10|>12" & VSP_NEW_LINE

Private Const CONST_COL_COUNT_ARR1 = 6
Private Const CONST_NO = 0
Private Const CONST_QUANTITY = 1
Private Const CONST_UNIT_SHORT_NAME = 2
Private Const CONST_PART_CODE = 3
Private Const CONST_PART_NAME = 4
Private Const CONST_PRICE = 5

Private Const SERVICE_COLUMN_COUNT = 5
Private Const SERVICE_CONST_QUANTITY = 0
Private Const SERVICE_CONST_UNIT = 1
Private Const SERVICE_CONST_DESCRIPTION = 2
Private Const SERVICE_CONST_PRICE = 3
Private Const SERVICE_CONST_NO = 4

Private CONST_F128_NO As String
Private CONST_F128_DATE As String
Private CONST_REQ_TYPE As String
Private CONST_SUPPLIER_ID As String
Private CONST_SUPPLIER_CODE As String
Private CONST_SUPPLIER_NAME As String
Private CONST_ADDRESS As String
Private CONST_F128_ID As String
Private CONST_F101_NO As String
Private CONST_ORG_ID As String
Private CONST_ORG_CODE As String
Private CONST_ORG_NAME As String
Private CONST_ORG_ADDRESS As String
Private CONST_AUTH_NAME As String
Private CONST_AUTH_POS As String
Private CONST_CONSIGN_LOC As String
Private CONST_CONSIGN_PERIOD As String
Private CONST_CONSIGN_PERIOD_TYPE As String
Private CONST_FINE_PERCENT As String
Private CONST_FINE_PERDAY As String
Private CONST_DESCRIPTION As String
Private CONST_UNIT As String
Private CONST_SUM As String
Private CONST_DESC1 As String
Private CONST_DESC2 As String
Private CONST_REMARK1 As String
Private CONST_REMARK2 As String
Private CONST_REMARK3 As String
Private CONST_REMARK4 As String
Private CONST_VAT_RATE As Double
Private CONST_VAT_TYPE As String
Private CONST_TOT_AMOUNT As Double
Private CONST_TOT_NONVAT As Double
Private CONST_TOT_VAT As Double
Private TOT_QUANTITY As Double

Private mCgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private m_strHdrTables(5) As String
Private m_strFormats(5) As String
Dim rowCount As Long
Dim rcode As Long
Dim pData() As String
Dim mXX As Long
Dim mYY As Double
Dim strprint As String
Dim pCol() As Long
Dim strformat As String
Dim mSumPriceAssign() As Double
Dim mSumPriceReal() As Double
Dim startY As Double
Dim mlastRec As Boolean
Dim startY1 As Double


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
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   
'   Set mcgrdArray = New CgrdArray
   
   If Not Operate(errcode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
'   Call Operate
   Previews = True
   
   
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

Private Sub mVSP_EndPage()
'mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft, startY1
'mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   
   With mVSP
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      If mlastRec = False Then
         Call PrintHeader
         startY1 = .currentY
      End If
      ' ======= Default Report Head  ================

  
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
   GetData = False
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "F128_NO", mParam("F128_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", mParam("BUDGET_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   

   If Not CallService(gSASc, "E6_GetF128", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

'   Output Data
   
      CONST_F128_ID = gSASc.SASDGetValue(rcode, "F128_ID")
      CONST_F101_NO = gSASc.SASDGetValue(rcode, "F101_NO")
      CONST_ORG_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
      CONST_ORG_CODE = gSASc.SASDGetValue(rcode, "ORG_CODE")
      CONST_ORG_NAME = gSASc.SASDGetValue(rcode, "ORG_NAME")
      CONST_ORG_ADDRESS = GetAddress(gSASc, rcode, ABBR_ADDRESS)
      CONST_F128_NO = gSASc.SASDGetValue(rcode, "F128_NO")
      CONST_F128_DATE = gSASc.SASDGetValue(rcode, "F128_DATE")
      CONST_REQ_TYPE = gSASc.SASDGetValue(rcode, "REQ_TYPE")
      gCurrReq_Type = CONST_REQ_TYPE
      CONST_AUTH_NAME = gSASc.SASDGetValue(rcode, "AUTH_NAME")
      CONST_AUTH_POS = gSASc.SASDGetValue(rcode, "AUTH_POS")
      CONST_CONSIGN_LOC = gSASc.SASDGetValue(rcode, "CONSIGN_LOC")
      CONST_CONSIGN_PERIOD = gSASc.SASDGetValue(rcode, "CONSIGN_PERIOD")
      CONST_CONSIGN_PERIOD_TYPE = gSASc.SASDGetValue(rcode, "CONSIGN_PERIOD_TYPE")
      CONST_FINE_PERCENT = gSASc.SASDGetValue(rcode, "FINE_PERCENT")
      CONST_FINE_PERDAY = gSASc.SASDGetValue(rcode, "FINE_PERDAY")
      CONST_SUPPLIER_CODE = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE")
      CONST_SUPPLIER_NAME = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME")
      CONST_ADDRESS = gSASc.SASDGetValue(rcode, "ADDRESS")
      
      CONST_TOT_AMOUNT = gSASc.SASDGetValue(rcode, "TOT_AMOUNT")
      CONST_TOT_NONVAT = gSASc.SASDGetValue(rcode, "TOT_AMOUNT_NOVAT")
      CONST_TOT_VAT = gSASc.SASDGetValue(rcode, "VAT_AMOUNT")
      
      CONST_VAT_RATE = gSASc.SASDGetValue(rcode, "VAT_RATE")
      CONST_VAT_TYPE = gSASc.SASDGetValue(rcode, "VAT_TYPE")
      CONST_DESC1 = gSASc.SASDGetValue(rcode, "DESC1")
      CONST_DESC2 = gSASc.SASDGetValue(rcode, "DESC2")
      
      CONST_REMARK1 = gSASc.SASDGetValue(rcode, "REMARK1")
      CONST_REMARK2 = gSASc.SASDGetValue(rcode, "REMARK2")
      CONST_REMARK3 = gSASc.SASDGetValue(rcode, "REMARK3")
      CONST_REMARK4 = gSASc.SASDGetValue(rcode, "REMARK4")
            
    'OUTPUT RELATION
      sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
      rowCount = val(sData)
      
      Set mCgrdArray = New CgrdArray
      TOT_QUANTITY = 0
      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
         mCgrdArray.init (CONST_COL_COUNT_ARR1)
         mCgrdArray.Clear
         ReDim pData(0 To CONST_COL_COUNT_ARR1 - 1) As String
         
         For i = 0 To rowCount - 1
   
            pData(CONST_NO) = gSASc.SASDGetValue(rcode, "F128_ORDER_N" & "[" & i & "]")
            
            pData(CONST_QUANTITY) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]") 'QUANTITY
            pData(CONST_UNIT_SHORT_NAME) = gSASc.SASDGetValue(rcode, "UNIT_SHORT_NAME" & "[" & i & "]") 'UNIT_SHORT_NAME
            pData(CONST_PART_CODE) = gSASc.SASDGetValue(rcode, "PART_CODE" & "[" & i & "]")
            pData(CONST_PART_NAME) = gSASc.SASDGetValue(rcode, "PART_NAME" & "[" & i & "]") 'PART_NAME
            pData(CONST_PRICE) = Format_Number(gSASc.SASDGetValue(rcode, "PRICE" & "[" & i & "]"), 2, True) 'PRICE
            TOT_QUANTITY = TOT_QUANTITY + pData(CONST_QUANTITY)
                    
            mCgrdArray.Add pData
   
         Next i
      
      'SERVICE
      ElseIf gCurrReq_Type = gFlagForRepair.Private Then
         mCgrdArray.init (SERVICE_COLUMN_COUNT)
         mCgrdArray.Clear
         ReDim pData(0 To SERVICE_COLUMN_COUNT - 1) As String

         For i = 0 To rowCount - 1
   
            pData(SERVICE_CONST_NO) = gSASc.SASDGetValue(rcode, "F128_ORDER_N" & "[" & i & "]")
            
            pData(SERVICE_CONST_QUANTITY) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]") 'QUANTITY
            pData(SERVICE_CONST_UNIT) = gSASc.SASDGetValue(rcode, "UNIT" & "[" & i & "]") 'UNIT
            pData(SERVICE_CONST_DESCRIPTION) = gSASc.SASDGetValue(rcode, "DESCRIPTION" & "[" & i & "]") 'DESCRIPTION
            pData(SERVICE_CONST_PRICE) = Format_Number(gSASc.SASDGetValue(rcode, "PRICE" & "[" & i & "]"), 2, True) 'PRICE
            
            TOT_QUANTITY = TOT_QUANTITY + pData(SERVICE_CONST_QUANTITY)
            mCgrdArray.Add pData
   
         Next i
      End If
         
   
   
   GetData = True

BEFORE_EXIT:
   
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
   
Resume
   
End Function

Private Function CDbl_EX(strTemp As String) As Double
On Error GoTo ErrHandle
   
   If Trim$(strTemp) = "" Then
      CDbl_EX = "0"
      GoTo BEFORE_EXIT
   End If
   
   CDbl_EX = CDbl(strTemp)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CDbl_EX")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub Print_Sub_DDtail()
On Error GoTo ErrHandle
Dim Index As Long
Dim strTemp As String
Dim strREAL_PRICE As String
Dim sumPrice As Double

         mVSP.TableBorder = tbAll
         If gCurrReq_Type <> gFlagForRepair.Private Then '"P"
            For Index = 1 To mCgrdArray.ItemCount
            
               strTemp = CStr((CDbl_EX(mCgrdArray(Index, CONST_QUANTITY)) * CDbl_EX(mCgrdArray(Index, CONST_PRICE))))
               
               If CONST_VAT_TYPE = "V" Then
                  If Index = mCgrdArray.ItemCount Then
                     'last detail, real price = all price - sum other price
                     strREAL_PRICE = Format_Number(CONST_TOT_NONVAT - sumPrice) '**********
                  Else
                     strREAL_PRICE = Format_Number(((CDbl_EX(strTemp) * 100) / (100 + CONST_VAT_RATE)), 2, True)
                  End If
               ElseIf CONST_VAT_TYPE = "E" Then
                  strREAL_PRICE = Format_Number(strTemp, 2, True)
               ElseIf CONST_VAT_TYPE = "N" Then
                  strREAL_PRICE = Format_Number(strTemp, 2, True)
               End If
               
               sumPrice = sumPrice + val(Replace(strREAL_PRICE, ",", ""))
                               
               strprint = mCgrdArray(Index, CONST_NO) & "|" & _
                        mCgrdArray(Index, CONST_PART_CODE) & "|" & _
                        mCgrdArray(Index, CONST_PART_NAME) & "|" & _
                        Format(mCgrdArray(Index, CONST_QUANTITY), "#,##0") & "|" & _
                        mCgrdArray(Index, CONST_UNIT_SHORT_NAME) & "|" & _
                        Format(mCgrdArray(Index, CONST_PRICE), "#,##0.00") & "|" & _
                        strREAL_PRICE & "" & VSP_NEW_LINE
               Call mVSP.AddTable_MAdj(DETAIL_FORMAT, strprint, pCol(), "|0.96|0.96||||")
            Next Index
         Else
            For Index = 1 To mCgrdArray.ItemCount
            
                strTemp = CStr((CDbl_EX(mCgrdArray(Index, SERVICE_CONST_QUANTITY)) * CDbl_EX(mCgrdArray(Index, SERVICE_CONST_PRICE))))
                
                If CONST_VAT_TYPE = "V" Then
                   strREAL_PRICE = Format_Number(((CDbl_EX(strTemp) * 100) / (100 + CONST_VAT_RATE)), 2, True)
                ElseIf CONST_VAT_TYPE = "E" Then
                   strREAL_PRICE = Format_Number(strTemp, 2, True)
                ElseIf CONST_VAT_TYPE = "N" Then
                   strREAL_PRICE = Format_Number(strTemp, 2, True)
                End If
                
                strprint = mCgrdArray(Index, SERVICE_CONST_NO) & "|" & _
                        "" & "|" & _
                        mCgrdArray(Index, SERVICE_CONST_DESCRIPTION) & "|" & _
                        Format(mCgrdArray(Index, SERVICE_CONST_QUANTITY), "#,##0") & "|" & _
                        mCgrdArray(Index, SERVICE_CONST_UNIT) & "|" & _
                        Format(mCgrdArray(Index, SERVICE_CONST_PRICE), "#,##0.00") & "|" & _
                        strREAL_PRICE & "" & VSP_NEW_LINE
               Call mVSP.AddTable_MAdj(DETAIL_FORMAT, strprint, pCol(), "|0.96|0.96||||")
            Next Index
         
         End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Sub_DDtail")
   Err.Raise gErrhandler.LastErrNo, "Print_Sub_DDtail", gErrhandler.LastErrMsg
End Sub


Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strType As String

   Operate = False
     With mVSP

      If Not GetData(errcode) Then GoTo BEFORE_EXIT
      
      .MarginTop = G_MARGINTOP
      .MarginBottom = 1000
      .MarginLeft = 550
      .MarginRight = 550
      .Orientation = C_ORIENTATION
      m_PWidth = mVSP.PageWidth
      m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
      
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP

'/////////////////////////////////StartDoc//////////////////////////////////////
      mblnPrintHeader = False
      .StartDoc (True)
      mblnPrintHeader = True

      .FontName = G_FONTNAMEDETAIL
      .FontSize = 16
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbNone
      .FontBold = True
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME2 & "|" & "" & VSP_NEW_LINE, pCol(), , , , , True)
      .FontBold = G_FONTBOLDDETAIL
      .currentY = .currentY + 200

      .FontSize = 14
           
      Call PrintHeader
      mYY = .currentY
      

'===================detail=========================
      Call Print_Sub_DDtail
      Call PrintEndDoc

      .EndDoc
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With

   Operate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
Resume
End Function

Private Sub PrintEndDoc()
On Error GoTo ErrHandle
   
   Dim strData As String
   Dim i As Long
   Dim dblTotal As Double
   Dim strVat As String
   Dim strREAL_PRICE As String
             
   dblTotal = CONST_TOT_AMOUNT
             
'   If CONST_VAT_TYPE = "V" Then
'      strREAL_PRICE = CStr((dblTotal * 100) / (100 + val(CONST_VAT_RATE)))
'      strVat = Format_Number((dblTotal - CDbl_EX(strREAL_PRICE)), 2, True)
'
'   ElseIf CONST_VAT_TYPE = "E" Then
'      '18/06/2548
'      strVat = Format_Number(CONST_TOT_VAT, 2, True)
'
'      ' 26/11/2553 Weeraya Leel.
'      dblTotal = Format_Number(CONST_TOT_AMOUNT, 2, True)
'
'   ElseIf CONST_VAT_TYPE = "N" Then
'       strVat = "0.00"
'
'   End If
   
   strVat = Format_Number(CONST_TOT_VAT, 2, True)
   
   dblTotal = Format_Number(CONST_TOT_AMOUNT, 2, True)
      
      
   strData = "ภาษีมูลค่าเพิ่ม  " & Format_Number(CONST_VAT_RATE, 2, True) & " %" & "|" & strVat
             
   Call mVSP.AddTable(COLUMN_FORMAT1, "", strData & "" & VSP_NEW_LINE, pCol(), , , , , True)
   
   mVSP.FontBold = True
   strData = "รวมเงิน" & "|" & _
             ConvertBathtoString(dblTotal) & "|" & _
             Format_Number(dblTotal, 2, True)
   Call mVSP.AddTable(COLUMN_FORMAT2, "", strData & "" & VSP_NEW_LINE, pCol(), , , , , True)
   mVSP.FontBold = G_FONTBOLDDETAIL
   
   mVSP.TableBorder = tbBox
   strData = "หมายเหตุ|" & vbCrLf
   Call mVSP.AddTable("<99|^1" & VSP_NEW_LINE, "", strData & "" & VSP_NEW_LINE, pCol(), , , , , True)
   mVSP.TableBorder = tbAll
   
   strData = "(ลงชื่อ)" & vbCrLf & vbCrLf & vbCrLf & "|" & _
             "(ลงชื่อ)"
   Call mVSP.AddTable(COLUMN_FORMAT3, "", strData & "" & VSP_NEW_LINE, pCol(), , , , , True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintEndDoc")
   Err.Raise gErrhandler.LastErrNo, "PrintEndDoc", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim dblLastY As Double
Dim lpos() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim tTableBorder As TableBorderSettings

   If Not mblnPrintHeader Then Exit Sub

tTableBorder = mVSP.TableBorder
      mVSP.FontSize = 12
      dblLastY = mVSP.currentY
      mVSP.TableBorder = tbAll
      m_strFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos(), VSP_NEW_LINE)
      sTableHead = "ลำดับที่|รหัส GPSC / รหัสพัสดุเดิม|รายละเอียดพัสดุ|จำนวนที่สั่ง|หน่วย|ราคาต่อหน่วย|มูลค่ารวม" & VSP_NEW_LINE
      Call mVSP.AddTable(m_strFormats(1), "", sTableHead, pCol(), , , , , , True)
mVSP.TableBorder = tTableBorder
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


