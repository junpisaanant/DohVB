VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCF102"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCF102"
Private Const SCREEN_ID = "ACCF102"
Private Const TITLE_NAME = "ใบแจ้งการขอโอนขายบิล"
Private Const C_ORIENTATION = orPortrait

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"
Private DETAIL_FORMAT2 As String '= "^!10|^!50|<!20|^!20;"
Private DETAIL_FORMAT3 As String '= "^!10|^!50|<!20|^!20;"

Private mCArray As CgrdArray
Private mCArray_Detail As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private sLAST_DATE As String

Dim stmp As String
Private mCollection As Collection
Dim sACCOUNT_SUBCODE As String
Dim sFUND_CODE As String

Dim RowCount As Long
Dim tmpi As Long
Dim tmphead As String
Dim iHeader As Integer

Private Enum COL
   FUND_CODE
   TRANSFER_NAME
   TRANSFER_CODE
   TRANSFER_AREA
   OWNER_NAME
   OWNER_CODE
   OWNER_AREA
   ACCOUNT_NAME
   ACCOUNT_CODE
   ACCOUNT_SUBCODE
   count
End Enum

Private Enum col_det
   ORG_ID
   FINANCE_PLACE
   AREA_CODE
   Org_name
   FUND_CODE
   FUND_ORG_CODE
   FUND_ACC_CODE
   DOC_NO
   TOTAL_AMT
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
Dim cls2 As clsPipeData
Dim RowCount As Long
Dim rowCount2 As Long
Dim tmpArray As CgrdArray
Dim tmpArray2 As CgrdArray
Dim sBGtype As String

GetData = False

   Set mCArray_Detail = New CgrdArray
   Set mCArray = New CgrdArray
   Call mCArray.Init(COL.count)
   Call mCArray_Detail.Init(col_det.count)
   Set cls = New clsPipeData
   Set mCollection = New Collection
   Set tmpArray2 = New CgrdArray
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_NO", mParam("SEND_NO")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_RepACCF102", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
 'Check data

   sACCOUNT_SUBCODE = mParam(FC_RPT_NAME_ACCOUNT_SUBCODE) 'SASDGetValue(gSaSc, rcode, "ACCOUNT_SUBCODE")
   sFUND_CODE = mParam(FC_RPT_NAME_FUND_CODE) 'SASDGetValue(gSaSc, rcode, "FUND_CODE")
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   RowCount = Val(SASDGetValue(gSaSc, rcode, "HEADER_ROW_COUNT"))
   Call cls.Init(gSaSc, RowPipe, RowCount, COL.count, rcode)
   
   For i = 0 To RowCount - 1
   
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      
      Call cls.SetValue(i, "HEADER_OF_DETAIL")
   
      pData(COL.FUND_CODE) = cls.GetValue(i)
      pData(COL.TRANSFER_NAME) = cls.GetValue(i)
      pData(COL.TRANSFER_CODE) = cls.GetValue(i)
      pData(COL.TRANSFER_AREA) = cls.GetValue(i)
      pData(COL.OWNER_NAME) = cls.GetValue(i)
      pData(COL.OWNER_CODE) = cls.GetValue(i)
      pData(COL.OWNER_AREA) = cls.GetValue(i)
      pData(COL.ACCOUNT_NAME) = cls.GetValue(i)
      pData(COL.ACCOUNT_CODE) = cls.GetValue(i)
      pData(COL.ACCOUNT_SUBCODE) = cls.GetValue(i)
   
      mCArray.Add pData
      
      ReDim pData(col_det.count) As String
      ReDim pData(0 To col_det.count) As String
      rowCount2 = Val(SASDGetValue(gSaSc, rcode, " DETAIL_ROW_COUNT[" & i & "]"))
      Call cls2.Init(gSaSc, columnpipe, rowCount2, col_det.count, rcode)
   
      Call cls2.SetValue(col_det.ORG_ID, "ORG_ID[" & i & "]")
      Call cls2.SetValue(col_det.FINANCE_PLACE, "FINANCE_PLACE[" & i & "]")
      Call cls2.SetValue(col_det.AREA_CODE, "AREA_CODE[" & i & "]")
      Call cls2.SetValue(col_det.Org_name, "ORG_NAME[" & i & "]")
      Call cls2.SetValue(col_det.FUND_CODE, "FUND_CODE[" & i & "]")
      Call cls2.SetValue(col_det.FUND_ORG_CODE, "FUND_ORG_CODE[" & i & "]")
      Call cls2.SetValue(col_det.FUND_ACC_CODE, "FUND_ACC_CODE[" & i & "]")
      Call cls2.SetValue(col_det.DOC_NO, "SEND_DOC_NO[" & i & "]")
      Call cls2.SetValue(col_det.TOTAL_AMT, "TOTAL_AMT[" & i & "]")
   
      Set tmpArray = New CgrdArray
      Call tmpArray.Init(col_det.count)
      
      Set tmpArray2 = New CgrdArray
      Call tmpArray2.Init(col_det.count)
   
      For j = 0 To rowCount2 - 1
   
         pData(col_det.ORG_ID) = cls2.GetValue(col_det.ORG_ID)
         pData(col_det.FINANCE_PLACE) = cls2.GetValue(col_det.FINANCE_PLACE)
         pData(col_det.AREA_CODE) = cls2.GetValue(col_det.AREA_CODE)
         pData(col_det.Org_name) = cls2.GetValue(col_det.Org_name)
         pData(col_det.FUND_CODE) = cls2.GetValue(col_det.FUND_CODE)
         pData(col_det.FUND_ORG_CODE) = cls2.GetValue(col_det.FUND_ORG_CODE)
         pData(col_det.FUND_ACC_CODE) = cls2.GetValue(col_det.FUND_ACC_CODE)
         pData(col_det.DOC_NO) = cls2.GetValue(col_det.DOC_NO)
         pData(col_det.TOTAL_AMT) = cls2.GetValue(col_det.TOTAL_AMT)
         
         tmpArray.Add pData
         ReDim pData(0 To col_det.count) As String
      Next j
      
      If j = 0 Then tmpArray.Add pData
      Call CloneMarray(tmpArray, tmpArray2)
      mCollection.Add tmpArray2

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

Private Sub PrintHeaderCondition(ByVal pTransferName As String, ByVal pTransferCode As String, ByVal pTransferArea As String, _
                                 ByVal pOwnerName As String, ByVal pOwnerCode As String, ByVal pOwnerArea As String, _
                                 ByVal pAccountName As String, ByVal pAccountCode As String, ByVal pAccountSubCode As String)
On Error GoTo ErrHandle
Dim fz As Long, fb As Long, tb As Long
Dim strprint As String
Dim COSNT_CONDITION_BOX_FORMAT As String
Dim mCol() As Long
Dim tmpY As Double

   With mvsp
      fz = .FontSize
      fb = .FontBold
      tb = .TableBorder
      
      .TableBorder = tbNone
      tmpY = .currentY
      
      .StartTable
      
         COSNT_CONDITION_BOX_FORMAT = "<9|<9|<9|<9|<9|<9|<5|<9|<10|<9|<7;"

         strprint = "||||||||||"
         Call .AddTable_MAdj(COSNT_CONDITION_BOX_FORMAT, strprint, mCol(), "")
         Call .AddTable_MAdj(COSNT_CONDITION_BOX_FORMAT, strprint, mCol(), "")
         Call .AddTable_MAdj(COSNT_CONDITION_BOX_FORMAT, strprint, mCol(), "")
         Call .AddTable_MAdj(COSNT_CONDITION_BOX_FORMAT, strprint, mCol(), "")
         Call .AddTable_MAdj(COSNT_CONDITION_BOX_FORMAT, strprint, mCol(), "")
         Call .AddTable_MAdj(COSNT_CONDITION_BOX_FORMAT, strprint, mCol(), "")
         Call .AddTable_MAdj(COSNT_CONDITION_BOX_FORMAT, strprint, mCol(), "")
         
         'Line 1
         Call .TableCell(4, tcColSpan, 2, 2, 2, 5): Call .TableCell("ที่ผู้ขอ", tcText, 2, 1): Call .TableCell("...............................................................................................", tcText, 2, 2)
         Call .TableCell(3, tcColSpan, 2, 6, 2, 8): Call .TableCell("วันที่ ..............................................", tcText, 2, 6)
         Call .TableCell(3, tcColSpan, 2, 9, 2, 11): Call .TableCell("เลขที่คลังรับ ..............................................", tcText, 2, 9)
         
         'Line 2
         Call .TableCell(2, tcColSpan, 3, 1, 3, 2): Call .TableCell("ส่วนราชการผู้โอน", tcText, 3, 1)
         Call .TableCell(3, tcColSpan, 3, 3, 3, 5): Call .TableCell(pTransferName, tcText, 3, 3): Call .TableCell(True, tcFontBold, 3, 3)
         Call .TableCell(2, tcColSpan, 3, 6, 3, 7): Call .TableCell("รหัสหน่วยงาน", tcText, 3, 6): Call .TableCell(pTransferCode, tcText, 3, 8)
         Call .TableCell("รหัสเขตท้องที่", tcText, 3, 9): Call .TableCell(pTransferArea, tcText, 3, 10)

         'Line 3
         Call .TableCell(2, tcColSpan, 4, 1, 4, 2): Call .TableCell("ส่วนราชการเจ้าของบัญชี", tcText, 4, 1)
         Call .TableCell(3, tcColSpan, 4, 3, 4, 5): Call .TableCell(pOwnerName, tcText, 4, 3): Call .TableCell(True, tcFontBold, 4, 3)
         Call .TableCell(2, tcColSpan, 4, 6, 4, 7): Call .TableCell("รหัสหน่วยงาน", tcText, 4, 6): Call .TableCell(pOwnerCode, tcText, 4, 8)
         Call .TableCell("รหัสเขตท้องที่", tcText, 4, 9): Call .TableCell(pOwnerArea, tcText, 4, 10)
         
         'Line 4
         Call .TableCell(2, tcColSpan, 5, 1, 5, 2): Call .TableCell("บัญชีที่ขอโอน", tcText, 5, 1)
         Call .TableCell(3, tcColSpan, 5, 3, 5, 5): Call .TableCell(pAccountName, tcText, 5, 3): Call .TableCell(True, tcFontBold, 5, 3)
         Call .TableCell(2, tcColSpan, 5, 6, 5, 7): Call .TableCell("รหัสบัญชีแยกประเภท", tcText, 5, 6): Call .TableCell(pAccountCode, tcText, 5, 8)
         Call .TableCell("บัญชีย่อย", tcText, 5, 9): Call .TableCell(pAccountSubCode, tcText, 5, 10)

         'Line 5
         Call .TableCell("เลขที่ใบนำส่ง", tcText, 6, 1)
         Call .TableCell(4, tcColSpan, 6, 2, 6, 5): Call .TableCell("...............................................................................................", tcText, 6, 2)

         'Draw Condition Bordor
         Call .TableCell(tbAll, tcColBorderLeft, 1, 1, 7, 1)
         Call .TableCell(tbAll, tcColBorderRight, 1, 11, 7, 11)
         
      .EndTable
      
      strprint = "||"
      Call DrawLineHorizonSpecial(mvsp, mCol(), COLUMN_FORMAT2, 1, 4)
      Call DrawLineVerticalSpecial(mvsp, mCol(), "^50|^20|^30;", 1, tmpY, .currentY)
      Call DrawLineVerticalSpecial(mvsp, mCol(), "^50|^20|^30;", 4, tmpY, .currentY)
               
      .FontSize = fz
      .FontBold = fb
      .TableBorder = tb

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderCondition")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderCondition", gErrhandler.LastErrMsg
End Sub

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
Dim count As Long
Dim tmpBG As String
Dim tmpVoucher As String
Dim dblTot As Double
Dim tmpY As Double
Dim adjFormat As String

   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "20|50|15|15;"
   COLUMN_FORMAT2 = "!0|^50|^20|^!30;"
   
   '               "!0|^15|^9|^24|^10|^10|^10|^10|^!12;"
   DETAIL_FORMAT = "!0|<16|^8|<28|^10|^8|^8|^10|>!12;"
   DETAIL_FORMAT2 = "^70|>30;"
   DETAIL_FORMAT3 = "^20|80;"
   
   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      iHeader = 1
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 12 'G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         
         count = 1
         
         For i = 1 To mCArray.ItemCount
         
            .TableBorder = tbAll

            dblTot = 0
            Call CloneMarray(mCollection(i), mCArray_Detail)
           
            For j = 1 To mCArray_Detail.ItemCount
            
               strprint = "|" & mCArray_Detail(j, col_det.FINANCE_PLACE) & "|" & mCArray_Detail(j, col_det.AREA_CODE) & "|" & _
                          mCArray_Detail(j, col_det.Org_name) & "|" & mCArray_Detail(j, col_det.FUND_CODE) & "|" & _
                          mCArray_Detail(j, col_det.FUND_ORG_CODE) & "|" & mCArray_Detail(j, col_det.FUND_ACC_CODE) & "|" & mCArray_Detail(j, col_det.DOC_NO) & _
                          "|" & Format_Money(mCArray_Detail(j, col_det.TOTAL_AMT))
               If mCArray_Detail(j, col_det.ORG_ID) = 162 Then
                    adjFormat = "|||0.70|||||"
               Else
                    adjFormat = "|||0.95|||||"
               End If
               
               Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), adjFormat)
               dblTot = dblTot + CDbl(Unformat_Money(mCArray_Detail(j, col_det.TOTAL_AMT)))
               
            Next j
            
            .TableBorder = tbColTopBottom
            strprint = "|จำนวนเงินตัวอักษร|เงิน" & ConvertNumtoString(dblTot) & "บาทถ้วน|รวม|" & Format_Money(str(dblTot))
            Call .AddTable_MAdj("!0|<16|<62|^10|>!12;", strprint, pcol(), "")
            
            .TableBorder = tbNone
            tmpY = .currentY
            .FreeLine
            strprint = "|ลงชื่อ||"
            Call .AddTable_MAdj("^70|>5|<20|<5;", strprint, pcol(), "")
            Call DrawDotUnderLine(mvsp, "^70|>5|<20|<5;", 3)
            
            strprint = "|(||)"
            Call .AddTable_MAdj("^70|>5|<20|<5;", strprint, pcol(), "")
            Call DrawDotUnderLine(mvsp, "^70|>5|<20|<5;", 3)
            
            .FreeLine
            
            strprint = "|ตำแหน่ง||"
            Call .AddTable_MAdj("^68|<7|<20|<5;", strprint, pcol(), "")
            Call DrawDotUnderLine(mvsp, "^68|<7|<20|<5;", 3)
            
            strprint = "|วันที่||"
            Call .AddTable_MAdj("^68|<5|<22|<5;", strprint, pcol(), "")
            Call DrawDotUnderLine(mvsp, "^68|<5|<22|<5;", 3)
            
            Call DrawLineVerticalSpecial(mvsp, pcol, "^0|^100|^0;", 1, tmpY, .currentY)
            Call DrawLineVerticalSpecial(mvsp, pcol, "^0|^100|^0;", 3, tmpY, .currentY)
            Call DrawLineHorizonSpecial(mvsp, pcol, "^0|^100;", 1, 2)
            
            iHeader = iHeader + 1
            If i <> mCArray.ItemCount Then .NewPage
         Next i

      .EndDoc
      
      Call PrintOverlayPageNo(mvsp)
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub mvsp_EndPage()
   'Call PrintFooterGlobal(mvsp, SCREEN_ID)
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
   
   With mvsp
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP

      Call .AddTable("^100|;", "", "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง รหัส " & sFUND_CODE & "/" & sACCOUNT_SUBCODE & "|;", pcol())
      Call .AddTable("^100|;", "", "บัญชีเงินขายบิลประจำปีงบประมาณ " & mParam("BUDGET_YEAR") & "|;", pcol())
'      Call .FreeLine
      Call .AddTable("^100|;", "", "ใบแจ้งการขอโอนขายบิล|;", pcol())
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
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
   Dim strprint As String
   Dim tbdTemp As TableBorderSettings
   Dim fbTemp As Boolean
   Dim i As Integer
   
   If Not mblnPrintHeader Then Exit Sub
      
   With mvsp
   
      tbdTemp = .TableBorder
      fbTemp = .FontBold
      
      i = iHeader
   
      .TableBorder = tbNone
      .FontBold = False
      strprint = "|||แบบ 8305"
      Call .AddTable_MAdj("0|^50|^20|>30;", strprint, pcol(), "")
      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT2, 1, 4)
      
      Call PrintHeaderCondition(mParam(FC_TRANSFER_NAME), mParam(FC_TRANSFER_CODE), mParam(FC_TRANSFER_AREA) _
            , mParam(FC_OWNER_NAME), mParam(FC_OWNER_CODE), mParam(FC_OWNER_AREA) _
            , mParam(FC_ACCOUNT_NAME), mParam(FC_ACCOUNT_CODE), mParam(FC_ACCOUNT_SUBCODE))
      
      .TableBorder = tbColumns
      
      strprint = "|โอนไปจังหวัด||ผู้รับโอน||||เลขที่|จำนวนเงิน"
      Call .AddTable_MAdj("!0|^24|^0|^54|^0|^0|^0|^10|^!12;", strprint, pcol(), "")
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!0|^24|^54|^10|^!12;", 1, 3)
      
      strprint = "|ชื่อจังหวัด|รหัส|ชื่อหน่วยงาน|รหัส|รหัส|รหัส|โอนขายบิล|"
      Call .AddTable_MAdj("!0|^16|^8|^28|^10|^8|^8|^10|^!12;", strprint, pcol(), "")
      
      strprint = "||เขตท้องที่||ศูนย์ต้นทุน|หน่วยงาน|บัญชีย่อย|GFMIS|"
      Call .AddTable_MAdj("!0|^16|^8|^28|^10|^8|^8|^10|^!12;", strprint, pcol(), "")
      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT2, 1, 4)
      
      .TableBorder = tbdTemp
      .FontBold = fbTemp
   End With

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


