VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCF301"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptACCF301"
Private Const SCREEN_ID = "ACCF301"
Private Const TITLE_NAME = "แบบแนบฎีกาแสดงรายการภาษี"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT1 As String '= "^30|^!15|^!10|<!30|^!15;"
Private DETAIL_FORMAT2 As String
Private COLUMN_ADJUST As String

Private mCArray As CgrdArray
Private mCArrayD As CgrdArray
Private mCollectDetail As Collection

Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Dim mYY As Double
Private mStartY As Double
Private mFlagDrawLine As Boolean

Private dTotal_Doc_Amt As Double
Private dTotal_Vat As Double
Private dTotal_Doc_No_Vat As Double
Private dTotal_Tax As Double
Private dTotal_Fine As Double
Private dTotal_Req_Amt As Double
Private sTotal_Doc_Amt As String
Private sTotal_Vat As String
Private sTotal_Doc_No_Vat As String
Private sTotal_Tax As String
Private sTotal_Fine As String
Private sTotal_Req_Amt As String
Private sCreateName As String
Private sCreatePos As String

Dim rcode As Long
Dim pData() As String
Dim strprint As String
Dim pDataReturn() As String
Dim Rowcount As Long
Dim Rowcount_EX As Long
Private sORG_NAME As String
Private sADDR_NO As String
Private sADDR_MOO As String
Private sADDR_BUILDING As String
Private sADDR_ROAD As String
Private sADDR_TUMBON As String
Private sADDR_AMPHUR As String
Private sADDR_PROVINCE As String
Private sADDR_POSTCODE As String
Private sTEL As String
Private sORG_TAX_ID As String
Dim EXP_NAME_ABBR() As String
Dim EXP_NAME_ABBR2() As String
Private sDate As String
Private sMonth As String
Private sYear As String
Private sReqNo As String
Private sSTATUS As String


Private Enum H_COL
   C_NO
   C_REQ_NO
   C_REQ_DATE
   C_REQ_PER_ID
   C_TAX_GROUP
   C_TAX_ID
   C_SUPPLIER_NAME
   C_SUPPLIER_ADDRESS
   C_SUPPLIER_PROVINCE
   C_SUPPLIER_POSTCODE
   C_TOT_DOC_AMT
   C_TOT_VAT_AMT
   C_TOT_DOC_AMT_NOVAT
   C_TOT_TAX_AMT
   C_TOT_FINE_AMT
   C_TOT_REQ_AMT
   C_CREATE_NAME
   C_CREATE_POS
   C_STATUS
   C_REASON
   C_COUNT
End Enum

Private Enum D_COL
   C_REQ_PER_ID
   C_EXP_NAME_ABBR
   C_DOC_AMT
   C_VAT_AMT
   C_DOC_AMT_NOVAT
   C_TAX_AMT
   C_FINE_AMT
   C_REQ_AMT
   C_COUNT
End Enum

Private countFlagY As Long
Private countFlagN As Long
Private countRentCon As Long
Private mReqDocNo As String
Private mPrintReportHeader As Boolean
Private mRptRowHeight As Double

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
  
   Set mCArrayD = New CgrdArray
   Set mCArray = New CgrdArray
   
   Call GetData(errCode)
   
   If errCode = RET_OK Or errCode = RET_DATA_NOT_FOUND Then
     Call PrintDetail
     Previews = True
   End If
   
'   If Not GetData(errCode) Then
''      Previews = False
''      GoTo BEFORE_EXIT
'   End If
'   Call PrintDetail
'      Previews = True
   
   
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

Private Sub mvsp_EndPage()
   
   With mvsp
      If mFlagDrawLine Then
         Call .DrawLine(.MarginLeft, mStartY, .MarginLeft, .currentY)  ' Left Line
         Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)  ' Bottom Line
      End If
   End With
   
End Sub

Private Sub mvsp_NewPage()
   On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim tblBorder As TableBorderSettings
   Dim pcol() As Long
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim i As Long
   Dim Wingdings2 As String
   Dim CHK As String
   Dim picLeftPos As Double
   Dim picTopPos As Double
   Dim picSize As Double
   Dim curY As Double
   
   CHK = "P"
   Wingdings2 = "Wingdings 2"

   With mvsp

      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      .FontSize = G_FONTSIZETOP
      
      If Not mblnNewPage Then Exit Sub

      picSize = (.PageWidth - .MarginLeft - .MarginRight) / 4
      picLeftPos = ((.PageWidth - .MarginLeft - .MarginRight - picSize) / 2) + .MarginLeft
      picTopPos = ((.PageHeight - .MarginTop - .MarginBottom - picSize) / 2)
      If sSTATUS = "N" Then
         Call .DrawPicture(LoadResPicture("CANCEL_RC", vbResBitmap), picLeftPos, picTopPos, _
                 picSize, picSize)
      End If

      If mPrintReportHeader Then
      
         If mReqDocNo <> sReqNo Then
            mReqDocNo = sReqNo
            Call PrintHeaderGlobal(mvsp, TITLE_NAME, "", "", , , , , , , False, False)
            For i = 1 To 3
               .StartTable
   
               If i = 1 Then
                  strprint = "สำหรับ || บริษัท หรือ ห้างหุ้นส่วนนิติบุคคล|สำหรับกรมบัญชีกลาง;"
               End If
               If i = 2 Then
                  strprint = "|| บุคคลธรรมดา|เลขที่รับ;"
               End If
               If i = 3 Then
   
                  Call DrawLineHorizonSpecial(mvsp, pcol(), ">50|^2|<33|^15;", 4, 4)
                  strprint = "||||"
                  Call .AddTable(">40|^2|<!43|^!15;", "", strprint, pcol, , , , , , True)
                  Call DrawLineHorizonSpecial(mvsp, pcol(), ">40|^2|<43|^15;", 4, 4)
               End If
               
               If i <> 3 Then
   
                  Call DrawLineHorizonSpecial(mvsp, pcol(), ">40|^2|<43|^15;", 4, 4)
                  Call .AddTable(">40|^2|<!43|^!15;", "", strprint, pcol, , , , , , True)
   
                  Call DrawLineHorizonSpecial(mvsp, pcol(), ">40|^2|<43|^15;", 4, 4)
               End If
   
               If i = 1 Then
                  Call .TableCell(Chr(163), tcText, 1, 2)
                  Call .TableCell(Wingdings2, tcFontName, 1, 2)
               End If
               If i = 2 Then
                  Call .TableCell(Chr(163), tcText, 1, 2)
                  Call .TableCell(Wingdings2, tcFontName, 1, 2)
               End If
      
               .EndTable
      
            Next i
            Call DrawLineHorizonSpecial(mvsp, pcol(), ">50|^2|<33|^15;", 4, 4)
            Call .FreeLine
            .StartTable
            Call .AddTable("<6|<10|>4|<10|<4|<4|<8|<25|<16|<13;", "", "ฎีกาเลขที่|" & sReqNo & _
                    "|เดือน|" & sMonth & "|พ.ศ.|" & sYear & "|ส่วนราชการ|" & sORG_NAME & _
                    "|เลขประจำตัวผู้เสียภาษีอากร|" & Format_TaxId(sORG_TAX_ID) & ";", pcol())
            Call .TableCell(True, tcFontBold, 1, 2)
            Call .TableCell(True, tcFontBold, 1, 4)
            Call .TableCell(True, tcFontBold, 1, 6)
            Call .TableCell(True, tcFontBold, 1, 8)
            Call .TableCell(True, tcFontBold, 1, 10)
            .EndTable
            
            .StartTable
            Call .AddTable("<11|<89;", "", "ที่ตั้งส่วนราชการ : |" & sADDR_NO & _
                    " ชื่ออาคาร/หมู่บ้าน " & IIf(Len(sADDR_BUILDING) = 0, "-", sADDR_BUILDING) & _
                    " ถนน " & IIf(Len(sADDR_ROAD) = 0, "-", sADDR_ROAD) & " ตำบล/แขวง " & IIf(Len( _
                    sADDR_TUMBON) = 0, "-", sADDR_TUMBON) & " อำเภอ/เขต " & IIf(Len(sADDR_AMPHUR) = _
                    0, "-", sADDR_AMPHUR) & " " & IIf(Len(sADDR_PROVINCE) = 0, "-", sADDR_PROVINCE) _
                    & " รหัสไปรษณีย์ " & IIf(Len(sADDR_POSTCODE) = 0, "-", sADDR_POSTCODE) & _
                    " โทรศัพท์ " & IIf(Len(sTEL) = 0, "-", sTEL) & ";", pcol())
            
            .EndTable
            
            curY = .currentY
            Call .FreeLine
            mRptRowHeight = .currentY - curY
         End If
      
      End If
         
      mStartY = .currentY
      .FontSize = 13
      Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
      Call .AddTable("^!4|^!30|^!12|^!10|^!8|^!10|^!16|^!10;", "", _
              "|เลขที่ประจำตัวประชาชน (กรณีเป็นบุคคลธรรมดา)|||||เงินหักผลักส่ง| ;", pcol())
      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 2, 2)
      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 7, 8)
      Call .AddTable("^!4|^!20|^!10|^!12|^!10|^!8|^!10|^!8|^!8|^!10;", "", _
              "ลำดับ|เลขประจำตัวผู้เสียภาษีอากร|สาขาที่|ประเภทเงินได้|จำนวนเงิน|ภาษีมูลค่าเพิ่ม|มูลค่าสินค้า|ภาษีเงินได้|ค่าปรับ|จำนวนเงินขอรับ ;", _
              pcol())
      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 2, 2)
      Call .AddTable(COLUMN_FORMAT, "", _
              "ที่|ชื่อและที่อยู่ของผู้ประกอบการ|พึงประเมินที่จ่าย|ที่เบิกตามฎีกา||หรือบริการ|หัก ณ ที่จ่าย|| ;", _
              pcol())
      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 2, 2)
      .FontSize = 12
      Call .AddTable(COLUMN_FORMAT, "", "|(ให้ระบุเลขที่ ตรอก/ซอย ถนน ตำบล/แขวง อำเภอ/เขต จังหวัด)||||||| ;", pcol())
      Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
      
      .FontSize = G_FONTSIZETOP
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long

Dim HColCnt As Long
Dim HRecCnt As Long

Dim DRowCnt As Long
Dim DRecCnt As Long

Dim clsH As clsPipeData
Dim clsD As clsPipeData

'Dim Rowcount As Long

GetData = False

   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_REQ_NO", mParam("FROM_REQ_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_REQ_NO", mParam("TO_REQ_NO")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCF301", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   sORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   sADDR_NO = SASDGetValue(gSaSc, rcode, "ADDR_NO")
   sADDR_MOO = SASDGetValue(gSaSc, rcode, "ADDR_MOO")
   sADDR_BUILDING = SASDGetValue(gSaSc, rcode, "ADDR_BUILDING")
   If sADDR_BUILDING = "" Then sADDR_BUILDING = "-"
   sADDR_ROAD = SASDGetValue(gSaSc, rcode, "ADDR_ROAD")
   sADDR_TUMBON = SASDGetValue(gSaSc, rcode, "ADDR_TUMBON")
   sADDR_AMPHUR = SASDGetValue(gSaSc, rcode, "ADDR_AMPHUR")
   sADDR_PROVINCE = SASDGetValue(gSaSc, rcode, "ADDR_PROVINCE")
   sADDR_POSTCODE = SASDGetValue(gSaSc, rcode, "ADDR_POSTCODE")
   sTEL = SASDGetValue(gSaSc, rcode, "TEL")
   sORG_TAX_ID = SASDGetValue(gSaSc, rcode, "ORG_TAX_ID")
   If sORG_TAX_ID = "" Then sORG_TAX_ID = "-"
   
   HRecCnt = val(SASDGetValue(gSaSc, rcode, "RECORD_CNT"))
   Rowcount = HRecCnt
   HColCnt = val(SASDGetValue(gSaSc, rcode, "HCOL_CNT"))
   
   Set clsH = New clsPipeData
   Set mCArray = New CgrdArray
   Set mCArrayD = New CgrdArray
   Set mCollectDetail = New Collection
      
   Call mCArray.Init(HColCnt)
   Call mCArrayD.Init(D_COL.C_COUNT)
   
   Call clsH.Init(gSaSc, RowPipe, HRecCnt, HColCnt, rcode)

   ReDim pData(0 To HColCnt) As String
   
   For i = 0 To HRecCnt - 1
      With clsH
         Call .SetValue(i, "F301")
         ' ส่วนของชื่อและที่อยู่ผู้ประกอบการ
         pData(H_COL.C_NO) = i + 1
         pData(H_COL.C_REQ_NO) = .GetValue(i)
         pData(H_COL.C_REQ_DATE) = .GetValue(i)
         pData(H_COL.C_REQ_PER_ID) = .GetValue(i)
         pData(H_COL.C_TAX_GROUP) = .GetValue(i)
         pData(H_COL.C_TAX_ID) = .GetValue(i)
         pData(H_COL.C_SUPPLIER_NAME) = .GetValue(i)
         pData(H_COL.C_SUPPLIER_ADDRESS) = .GetValue(i)
         pData(H_COL.C_SUPPLIER_PROVINCE) = .GetValue(i)
         pData(H_COL.C_SUPPLIER_POSTCODE) = .GetValue(i)
         pData(H_COL.C_TOT_DOC_AMT) = Format_Number(.GetValue(i))
         pData(H_COL.C_TOT_VAT_AMT) = Format_Number(.GetValue(i))
         pData(H_COL.C_TOT_DOC_AMT_NOVAT) = Format_Number(.GetValue(i))
         pData(H_COL.C_TOT_TAX_AMT) = Format_Number(.GetValue(i))
         pData(H_COL.C_TOT_FINE_AMT) = Format_Number(.GetValue(i))
         pData(H_COL.C_TOT_REQ_AMT) = Format_Number(.GetValue(i))
         pData(H_COL.C_CREATE_NAME) = .GetValue(i)
         pData(H_COL.C_CREATE_POS) = .GetValue(i)
         pData(H_COL.C_STATUS) = .GetValue(i)
         pData(H_COL.C_REASON) = .GetValue(i)
         mCArray.Add pData
         
         If i = 0 Then
            sYear = Left(pData(H_COL.C_REQ_DATE), 4) + 543
            sMonth = LongMonthTH(val(Mid$(pData(H_COL.C_REQ_DATE), 6, 2)))
            sReqNo = pData(H_COL.C_REQ_NO)
            sSTATUS = pData(H_COL.C_STATUS)
         End If
         
         'ส่วนรายละเอียดรายการประเภทเงินได้พึงประเมินที่จ่าย
         DRowCnt = val(SASDGetValue(gSaSc, rcode, "REF_CNT[" & i & "]"))
         Set clsD = New clsPipeData
         Set mCArrayD = New CgrdArray
         
         Call mCArrayD.Init(D_COL.C_COUNT)
         Call clsD.Init(gSaSc, columnpipe, DRowCnt, D_COL.C_COUNT, rcode)
         ReDim pData(0 To D_COL.C_COUNT) As String
         
         With clsD
            Call .SetValue(D_COL.C_EXP_NAME_ABBR, "EXP_NAME_ABBR[" & i & "]")
            Call .SetValue(D_COL.C_DOC_AMT, "DOC_AMT[" & i & "]")
            Call .SetValue(D_COL.C_VAT_AMT, "VAT_AMT[" & i & "]")
            Call .SetValue(D_COL.C_DOC_AMT_NOVAT, "DOC_AMT_NOVAT[" & i & "]")
            Call .SetValue(D_COL.C_TAX_AMT, "TAX_AMT[" & i & "]")
            Call .SetValue(D_COL.C_FINE_AMT, "FINE_AMT[" & i & "]")
            Call .SetValue(D_COL.C_REQ_AMT, "REQ_AMT[" & i & "]")

            For j = 0 To DRowCnt - 1
               pData(D_COL.C_EXP_NAME_ABBR) = .GetValue(D_COL.C_EXP_NAME_ABBR)
               pData(D_COL.C_DOC_AMT) = Format_Number(.GetValue(D_COL.C_DOC_AMT))
               pData(D_COL.C_VAT_AMT) = Format_Number(.GetValue(D_COL.C_VAT_AMT))
               pData(D_COL.C_DOC_AMT_NOVAT) = Format_Number(.GetValue(D_COL.C_DOC_AMT_NOVAT))
               pData(D_COL.C_TAX_AMT) = Format_Number(.GetValue(D_COL.C_TAX_AMT))
               pData(D_COL.C_FINE_AMT) = Format_Number(.GetValue(D_COL.C_FINE_AMT))
               pData(D_COL.C_REQ_AMT) = Format_Number(.GetValue(D_COL.C_REQ_AMT))
               mCArrayD.Add pData
            Next j
            
            mCollectDetail.Add mCArrayD
         End With
         
      End With
      
         ReDim pData(0 To HColCnt) As String
   Next i
   
'Dim pSASD As Long
'Dim rcode As Long
'Dim i As Long
'Dim j As Long
'Dim cls As clsPipeData
'Dim sMoneyType As String
'Dim dSum As Double
'Dim dMoney_AMT As Double
'Dim sReqPerId As String
'
'   GetData = False
'
'   dTotal_Doc_Amt = 0
'   dTotal_Vat = 0
'   dTotal_Doc_No_Vat = 0
'   dTotal_Tax = 0
'   dTotal_Fine = 0
'   dTotal_Req_Amt = 0
'   Set mCArray = New CgrdArray
'   Call mCArray.Init(H_COL.count)
'   Set cls = New clsPipeData
'   pSASD = gSaSc.SASDAlloc
'
'   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'
'   'input Data
'   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "FROM_REQ_NO", mParam("FROM_REQ_NO")) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "TO_REQ_NO", mParam("TO_REQ_NO")) Then GoTo BEFORE_EXIT
'   If Not CallService(gSaSc, "A3_RptACCF301", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'
'   'Check data
'
'
''   Output Data
'
'      sORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
'      sADDR_NO = SASDGetValue(gSaSc, rcode, "ADDR_NO")
'      sADDR_MOO = SASDGetValue(gSaSc, rcode, "ADDR_MOO")
'      sADDR_BUILDING = SASDGetValue(gSaSc, rcode, "ADDR_BUILDING")
'      If sADDR_BUILDING = "" Then sADDR_BUILDING = "-"
'      sADDR_ROAD = SASDGetValue(gSaSc, rcode, "ADDR_ROAD")
'      sADDR_TUMBON = SASDGetValue(gSaSc, rcode, "ADDR_TUMBON")
'      sADDR_AMPHUR = SASDGetValue(gSaSc, rcode, "ADDR_AMPHUR")
'      sADDR_PROVINCE = SASDGetValue(gSaSc, rcode, "ADDR_PROVINCE")
'      sADDR_POSTCODE = SASDGetValue(gSaSc, rcode, "ADDR_POSTCODE")
'      sTEL = SASDGetValue(gSaSc, rcode, "TEL")
'      sORG_TAX_ID = SASDGetValue(gSaSc, rcode, "ORG_TAX_ID")
'      If sORG_TAX_ID = "" Then sORG_TAX_ID = "-"
'      'sSTATUS = SASDGetValue(gSaSc, rcode, "STATUS")
'
'      rowCount = val(SASDGetValue(gSaSc, rcode, "RECORD_CNT"))
'      Call cls.Init(gSaSc, RowPipe, rowCount, H_COL.count, rcode)
'      If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
'      ReDim EXP_NAME_ABBR(0 To rowCount)
'
'      mCArray.Clear
'      ReDim pData(0 To H_COL.count) As String
'      For i = 0 To rowCount - 1
'         Call cls.SetValue(i, "RECORD")
'         pData(H_COL.C_NO) = i + 1
'         pData(H_COL.C_REQ_NO) = cls.GetValue(i)
'         pData(H_COL.C_REQ_DATE) = cls.GetValue(i)
'         pData(H_COL.C_REQ_PER_ID) = cls.GetValue(i)
'         pData(H_COL.C_TAX_GROUP) = cls.GetValue(i)
'         pData(H_COL.C_TAX_ID) = cls.GetValue(i)
'         pData(H_COL.C_SUPPLIER_NAME) = cls.GetValue(i)
'         pData(H_COL.C_SUPPLIER_ADDRESS) = cls.GetValue(i)
'         pData(H_COL.C_SUPPLIER_PROVINCE) = cls.GetValue(i)
'         pData(H_COL.C_SUPPLIER_POSTCODE) = cls.GetValue(i)
'         pData(H_COL.C_TOT_DOC_AMT) = Format_Number(cls.GetValue(i))
'         pData(H_COL.C_TOT_VAT_AMT) = Format_Number(cls.GetValue(i))
'         pData(H_COL.C_TOT_DOC_AMT_NOVAT) = Format_Number(cls.GetValue(i))
'         pData(H_COL.C_TOT_TAX_AMT) = Format_Number(cls.GetValue(i))
'         pData(H_COL.C_TOT_FINE_AMT) = Format_Number(cls.GetValue(i))
'         pData(H_COL.C_TOT_REQ_AMT) = Format_Number(cls.GetValue(i))
'         pData(H_COL.C_CREATE_NAME) = cls.GetValue(i)
'         pData(H_COL.C_CREATE_POS) = cls.GetValue(i)
'         pData(H_COL.C_STATUS) = cls.GetValue(i)
'         pData(H_COL.C_REASON) = cls.GetValue(i)
'
'         If i = 0 Then
'            'sDate = CInternalToThaiLongDate(pData(H_COL.C_REQ_DATE))
'            sYear = Left(pData(H_COL.C_REQ_DATE), 4) + 543
'            sMonth = LongMonthTH(val(Mid$(pData(H_COL.C_REQ_DATE), 6, 2)))
'            'sMonth = Replace(sDate, sYear, "", 1, 2, vbBinaryCompare)
'            'sMonth = Replace(sMonth, Left(sDate, 2), "", 1, 2, vbBinaryCompare)
'            sReqNo = pData(H_COL.C_REQ_NO)
'            sSTATUS = pData(H_COL.C_STATUS)
'         End If
'
'         Rowcount_EX = val(SASDGetValue(gSaSc, rcode, "EXPENSE_CNT"))
''
''         ReDim EXP_NAME_ABBR2(0 To Rowcount_EX - 1)
''         For j = 0 To Rowcount_EX - 1
''            EXP_NAME_ABBR2(j) = Replace(SASDGetValue(gSaSc, rcode, "EXP_NAME_ABBR"), "|", "", 1, 2, vbBinaryCompare)
''            If j = 0 Then EXP_NAME_ABBR(i) = EXP_NAME_ABBR2(j)
''            If j > 0 And EXP_NAME_ABBR2(j) <> "" Then EXP_NAME_ABBR(i) = EXP_NAME_ABBR(i) & " ," & EXP_NAME_ABBR2(j)
''
''         Next j
''         pData(H_COL.C_EXP_NAME_ABBR) = EXP_NAME_ABBR(i)
'         mCArray.Add pData
'
'      Next i
   
'      Rowcount_EX = val(SASDGetValue(gSaSc, rcode, "EXPENSE_CNT"))
'      Set cls = New clsPipeData
'
'      With cls
'         If Not .Init(gSaSc, ColumnPipe, Rowcount_EX, COL_DETAIL.count, rcode) Then
'            GoTo BEFORE_EXIT
'         End If
'
'         Call .SetValue(COL_DETAIL.C_EXP_NAME_ABBR, "EXP_NAME_ABBR")
'         Call .SetValue(COL_DETAIL.C_REQ_PER_ID, "REQ_PER_ID")
'
'
'         For i = 1 To Rowcount_EX
'            sReqPerId = .GetValue(COL_DETAIL.C_REQ_PER_ID)
'
'            For j = 1 To mCArray.ItemCount
'               If sReqPerId = mCArray(j, H_COL.C_REQ_PER_ID) Then
'                  mCArray(j, H_COL.C_EXP_NAME_ABBR) = mCArray(j, H_COL.C_EXP_NAME_ABBR) & IIf(Len(mCArray(j, H_COL.C_EXP_NAME_ABBR)) = 0, "", ",") & .GetValue(COL_DETAIL.C_EXP_NAME_ABBR)
'                  Exit For
'               End If
'            Next j
'         Next i
'      End With

'   sTotal_Doc_Amt = Format_Number(str$(dTotal_Doc_Amt))
'   sTotal_Vat = Format_Number(str$(dTotal_Vat))
'   sTotal_Doc_No_Vat = Format_Number(str$(dTotal_Doc_No_Vat))
'   sTotal_Tax = Format_Number(str$(dTotal_Tax))
'   sTotal_Fine = Format_Number(str$(dTotal_Fine))
'   sTotal_Req_Amt = Format_Number(str$(dTotal_Req_Amt))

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
   Dim d As Long
   Dim strprint As String
   Dim pcol() As Long
   Dim errCode As Long
   Dim strFormat As String
   Dim strFormat2 As String
   Dim strFormat3 As String
   Dim strFormat4 As String

   Dim strDtlPrint As String

   Dim curY As Double
   Dim CurY2 As Double
   Dim curY_ver As Double
   Dim dblLastY As Double
   Dim txtHi As Double
   Dim Row_id As Integer
   Dim strTmp As String
   Dim strType As String
   Dim strMtype As String
   Dim sMoneyType As String
   Dim seq As Integer

   C_HEAD_FILE_FORMAT = "<100;"
   COLUMN_FORMAT = "^!4|^!30|^!12|^!10|^!8|^!10|^!8|^!8|^!10;"
   DETAIL_FORMAT1 = "^!4|^!30|^!12|>!10|>!8|>!10|>!8|>!8|>!10;"
   DETAIL_FORMAT2 = "^!4|<!30|<!12|>!10|>!8|>!10|>!8|>!8|>!10;"
   COLUMN_ADJUST = "0|0|0.85|0|0|0|0|0|0"

   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = 400
      .MarginLeft = 400 'G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT

      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
      '/////////////////////////////////StartDoc//////////////////////////////////////
      sSTATUS = mCArray(1, H_COL.C_STATUS)
      mPrintReportHeader = True
      .StartDoc (True)
         
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbNone
         
      seq = 0
      dTotal_Doc_Amt = 0
      dTotal_Vat = 0
      dTotal_Doc_No_Vat = 0
      dTotal_Tax = 0
      dTotal_Fine = 0
      dTotal_Req_Amt = 0
         
      For i = 1 To Rowcount
      
         mFlagDrawLine = True
                        
         sReqNo = mCArray(i, H_COL.C_REQ_NO)
         
         sYear = Left(mCArray(i, H_COL.C_REQ_DATE), 4) + 543
         sMonth = LongMonthTH(val(Mid$(mCArray(i, H_COL.C_REQ_DATE), 6, 2)))
         sCreateName = mCArray(i, H_COL.C_CREATE_NAME)
         sCreatePos = mCArray(i, H_COL.C_CREATE_POS)
         
         If sReqNo <> mReqDocNo And i > 1 Then
            ' พิมพ์ลายน้ำ "ยกเลิก" ด้วย Status รายการก่อนหน้า
            ' ก่อนจะพิมพ์บรรทัดรวม
            sSTATUS = mCArray(i - 1, H_COL.C_STATUS)
            Call printFooter(pcol)
            
            ' พิมพ์ลายน้ำ ด้วย Status รายการปัจจุบัน
            sSTATUS = mCArray(i, H_COL.C_STATUS)
            .NewPage
            seq = 0
         End If
         
         seq = seq + 1
         Call .AddTable(DETAIL_FORMAT1, "", "||||||||;", pcol())
         Call .AddTable(DETAIL_FORMAT1, "", "|" & Format_TaxId(mCArray(i, H_COL.C_TAX_ID)) & _
                 "|||||||;", pcol())
                       
         Call CloneCGridArray(mCollectDetail(i), mCArrayD)
         For d = 1 To mCArrayD.ItemCount
            strDtlPrint = ""
            
            If d = 1 And mCArrayD.ItemCount <= 1 Then
               strDtlPrint = seq & _
                      "|" & mCArray(i, H_COL.C_SUPPLIER_NAME) & vbNewLine & _
                       mCArray(i, H_COL.C_SUPPLIER_ADDRESS) & _
                       " " & mCArray(i, H_COL.C_SUPPLIER_PROVINCE) & _
                       " " & mCArray(i, H_COL.C_SUPPLIER_POSTCODE) & _
                       "|" & mCArrayD(d, D_COL.C_EXP_NAME_ABBR) & _
                       "|" & mCArrayD(d, D_COL.C_DOC_AMT) & _
                       "|" & mCArrayD(d, D_COL.C_VAT_AMT) & _
                       "|" & mCArrayD(d, D_COL.C_DOC_AMT_NOVAT) & _
                       "|" & mCArrayD(d, D_COL.C_TAX_AMT) & _
                       "|" & mCArrayD(d, D_COL.C_FINE_AMT) & _
                       "|" & mCArrayD(d, D_COL.C_REQ_AMT) & ";"
                  
            ElseIf d = 1 And mCArrayD.ItemCount > 1 Then
               strDtlPrint = seq & "|" & _
                        mCArray(i, H_COL.C_SUPPLIER_NAME) & _
                        "|" & mCArrayD(d, D_COL.C_EXP_NAME_ABBR) & _
                        "|" & mCArrayD(d, D_COL.C_DOC_AMT) & _
                        "|" & mCArrayD(d, D_COL.C_VAT_AMT) & _
                        "|" & mCArrayD(d, D_COL.C_DOC_AMT_NOVAT) & _
                        "|" & mCArrayD(d, D_COL.C_TAX_AMT) & _
                        "|" & mCArrayD(d, D_COL.C_FINE_AMT) & _
                        "|" & mCArrayD(d, D_COL.C_REQ_AMT) & ";"
                  
            ElseIf d = 2 And mCArrayD.ItemCount > 1 Then
               strDtlPrint = "|" & mCArray(i, H_COL.C_SUPPLIER_ADDRESS) & _
                             " " & mCArray(i, H_COL.C_SUPPLIER_PROVINCE) & _
                             " " & mCArray(i, H_COL.C_SUPPLIER_POSTCODE) & _
                             "|" & mCArrayD(d, D_COL.C_EXP_NAME_ABBR) & _
                             "|" & mCArrayD(d, D_COL.C_DOC_AMT) & _
                             "|" & mCArrayD(d, D_COL.C_VAT_AMT) & _
                             "|" & mCArrayD(d, D_COL.C_DOC_AMT_NOVAT) & _
                             "|" & mCArrayD(d, D_COL.C_TAX_AMT) & _
                             "|" & mCArrayD(d, D_COL.C_FINE_AMT) & _
                             "|" & mCArrayD(d, D_COL.C_REQ_AMT) & ";"
            Else
               strDtlPrint = "||" & mCArrayD(d, D_COL.C_EXP_NAME_ABBR) & _
                             "|" & mCArrayD(d, D_COL.C_DOC_AMT) & _
                             "|" & mCArrayD(d, D_COL.C_VAT_AMT) & _
                             "|" & mCArrayD(d, D_COL.C_DOC_AMT_NOVAT) & _
                             "|" & mCArrayD(d, D_COL.C_TAX_AMT) & _
                             "|" & mCArrayD(d, D_COL.C_FINE_AMT) & _
                             "|" & mCArrayD(d, D_COL.C_REQ_AMT) & ";"
            End If
                  
            Call .AddTable_MAdj(DETAIL_FORMAT2, strDtlPrint, pcol(), COLUMN_ADJUST)

            dTotal_Doc_Amt = dTotal_Doc_Amt + val(UnFormat_Number(mCArrayD(d, D_COL.C_DOC_AMT)))
            dTotal_Vat = dTotal_Vat + val(UnFormat_Number(mCArrayD(d, D_COL.C_VAT_AMT)))
            dTotal_Doc_No_Vat = dTotal_Doc_No_Vat + val(UnFormat_Number(mCArrayD(d, D_COL.C_DOC_AMT_NOVAT)))
            dTotal_Tax = dTotal_Tax + val(UnFormat_Number(mCArrayD(d, D_COL.C_TAX_AMT)))
            dTotal_Fine = dTotal_Fine + val(UnFormat_Number(mCArrayD(d, D_COL.C_FINE_AMT)))
            dTotal_Req_Amt = dTotal_Req_Amt + val(UnFormat_Number(mCArrayD(d, D_COL.C_REQ_AMT)))
         Next d
            
         Call DrawLineHorizonSpecial(mvsp, pcol(), "100|;", 1, 1)
            
         mReqDocNo = sReqNo
            
      Next i
      
      mFlagDrawLine = True
      Call printFooter(pcol)

      .EndDoc

      '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub printFooter(pcol() As Long)
Dim FooterHeight As Double
Dim calcMode As Boolean

   With mvsp
      calcMode = True
   
REPRINT:
      If Not calcMode Then
         If .currentY + FooterHeight > .PageHeightBeforeNewPage Then
            mPrintReportHeader = False
            Debug.Print ("BEFORE NEW PAGE & PRINT SUMMARY ROW mFlagDrawLine = " & mFlagDrawLine)
            .NewPage
            mPrintReportHeader = True
         End If
      End If
      
      If calcMode Then
         Call CalTable(mvsp, pcol(), "^4|<30|>!12|>!10|>!8|>!10|>!8|>!8|>!10;", "||รวม |" & sTotal_Doc_Amt & "|" & sTotal_Vat & "|" & sTotal_Doc_No_Vat & "|" & sTotal_Tax & "|" & sTotal_Fine & "|" & sTotal_Req_Amt & ";", FooterHeight)
      Else
         
         sTotal_Doc_Amt = Format_Number(str$(dTotal_Doc_Amt))
         sTotal_Vat = Format_Number(str$(dTotal_Vat))
         sTotal_Doc_No_Vat = Format_Number(str$(dTotal_Doc_No_Vat))
         sTotal_Tax = Format_Number(str$(dTotal_Tax))
         sTotal_Fine = Format_Number(str$(dTotal_Fine))
         sTotal_Req_Amt = Format_Number(str$(dTotal_Req_Amt))
         
         mFlagDrawLine = False
         Call .DrawLine(.MarginLeft, mStartY, .MarginLeft, .currentY)
         
         Call .AddTable("^4|<30|>!12|>!10|>!8|>!10|>!8|>!8|>!10;", "", "||รวม |" & sTotal_Doc_Amt & "|" & sTotal_Vat & "|" & sTotal_Doc_No_Vat & "|" & sTotal_Tax & "|" & sTotal_Fine & "|" & sTotal_Req_Amt & ";", pcol())
         Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 4, 9)
         .currentY = .currentY - 50
         Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 4, 9)
            
         dTotal_Doc_Amt = 0
         dTotal_Vat = 0
         dTotal_Doc_No_Vat = 0
         dTotal_Tax = 0
         dTotal_Fine = 0
         dTotal_Req_Amt = 0
         
      End If
      
      If calcMode Then
         Call CalTable(mvsp, pcol(), "<100|;", "|", FooterHeight)
         Call CalTable(mvsp, pcol(), ">58|>2|>25|<15;", "ลงชื่อ|||;", FooterHeight)
         Call CalTable(mvsp, pcol(), ">60|<25|<15;", "|(|" & Space$(50) & "|);", FooterHeight)
         Call CalTable(mvsp, pcol(), ">60|<25|<15;", "ตำแหน่ง||" & Space$(50) & "|;", FooterHeight)
         
         calcMode = False
         GoTo REPRINT
      Else
         Call .FreeLine
         Call .AddTable(">58|>2|>25|<15;", "", "ลงชื่อ|||;", pcol())
         Call DrawDotLine(mvsp, ">60|<25|<15;", 2, 2)
         Call .AddTable(">58|>2|^25|<15;", "", "|(|" & "                                                  " & "|);", pcol())
         Call DrawDotLine(mvsp, ">60|<25|<15;", 2, 2)
         Call .AddTable(">58|>2|^25|<15;", "", "ตำแหน่ง||" & "                                                  " & "|;", pcol())
         Call DrawDotLine(mvsp, ">60|>25|<15;", 2, 2)
         
      End If
   
   End With
End Sub



