VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR306"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR306"
Private Const SCREEN_ID = "ACCR306"
Private Const TITLE_NAME = "ทะเบียนคุมฎีกาเบิก"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"
Private SUM_ORG_FORMAT As String
Private SUMMARY_FORMAT As String
Private COLUMN_ADJUST As String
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
Private sLAST_DATE As String

Private mTotReqCnt As String
Private mTotDirectAmt As String
Private mTotPastAmt As String
Private mTotAmt As String
Private mLastPage As String

Dim Rowcount As Long
Dim tmpi As Long

Dim isLastPage As Boolean

Private Enum COL
   REQ_ID = 0
   C_ORG_ID
   C_ORG_CODE
   C_ORG_NAME
   REQ_NO
   Req_Type
   LOADED_DATE
   SAP_R3_NO
   REQ_ID_DETAIL
   GFMIS_ACC_CODE
   GFMIS_ACC_NAME
   acc_code
   ACC_NAME
   DEBIT_AMT
   TOTAL_DOC_AMT_NOVAT
   TOTAL_TAX_AMT
   TOTAL_FINE_AMT
   TOTAL_REQ_AMT
   doc_no
   DOC_DATE
   REQ_NAME
   C_STATUS
   DETAIL_COUNT
   SEQ_NO
   C_DATA_TYPE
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
     mLastPage = "N"
     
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
Dim Rowcount As Long
Dim rowcount2 As Long

GetData = False
   
   Set mCArray = New CgrdArray
   
   Call mCArray.Init(COL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", Unformat_Org(mParam("ORG_CODE_FR"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(mParam("ORG_CODE_TO"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_REQ_DATE", DateDMY2YMD(mParam("FROM_REQ_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_REQ_DATE", DateDMY2YMD(mParam("TO_REQ_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DOC_DATE", DateDMY2YMD(mParam("FROM_DOC_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DOC_DATE", DateDMY2YMD(mParam("TO_DOC_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_REQ_NO", mParam("FROM_REQ_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_REQ_NO", mParam("TO_REQ_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", mParam("STATUS")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_TYPE", mParam("REQ_TYPE")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR306", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   
   'Check data
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RECORD_CNT"))
   Call cls.Init(gSaSc, RowPipe, Rowcount, COL.count, rcode)
    
   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      Call cls.SetValue(i, "RECORD")
       pData(COL.REQ_ID) = cls.GetValue(i)
'       pData(COL.C_ORG_ID) = cls.GetValue(i)
       pData(COL.C_ORG_CODE) = cls.GetValue(i)
       pData(COL.C_ORG_NAME) = cls.GetValue(i)
       
       pData(COL.REQ_NO) = cls.GetValue(i)
       pData(COL.Req_Type) = cls.GetValue(i)
       If pData(COL.Req_Type) = REQUEST_TYPE_1 Then
         pData(COL.Req_Type) = "จ่ายตรง"
       Else
         pData(COL.Req_Type) = "จ่ายผ่าน"
       End If
       pData(COL.LOADED_DATE) = cls.GetValue(i)
       pData(COL.SAP_R3_NO) = cls.GetValue(i)
       pData(COL.TOTAL_DOC_AMT_NOVAT) = cls.GetValue(i)
       pData(COL.TOTAL_TAX_AMT) = cls.GetValue(i)
       pData(COL.TOTAL_FINE_AMT) = cls.GetValue(i)
       pData(COL.TOTAL_REQ_AMT) = cls.GetValue(i)
       pData(COL.doc_no) = cls.GetValue(i)
       pData(COL.DOC_DATE) = cls.GetValue(i)
       pData(COL.REQ_NAME) = cls.GetValue(i)
'       pData(COL.C_STATUS) = cls.GetValue(i)
       pData(COL.SEQ_NO) = i + 1
              
      rowcount2 = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT[" & i & "]"))
      pData(DETAIL_COUNT) = rowcount2
      
      
      Call cls2.Init(gSaSc, RowPipe, rowcount2, COL.count, rcode)
      
      For j = 0 To rowcount2 - 1
         Call cls2.SetValue(j, "RECORD[" & i & "]")
         pData(COL.REQ_ID_DETAIL) = cls2.GetValue(j)
         pData(COL.GFMIS_ACC_CODE) = cls2.GetValue(j)
         pData(COL.GFMIS_ACC_NAME) = cls2.GetValue(j)
         pData(COL.acc_code) = cls2.GetValue(j)
         pData(COL.ACC_NAME) = cls2.GetValue(j)
         pData(COL.DEBIT_AMT) = cls2.GetValue(j)
         pData(COL.C_STATUS) = cls2.GetValue(j)
         pData(COL.C_ORG_ID) = cls2.GetValue(j)
         mCArray.Add pData
         ReDim pData(0 To COL.count) As String
      Next j
      
      If j = 0 Then mCArray.Add pData
      
   Next i
   
   'Get Summary
   mTotReqCnt = FormatNumber(SASDGetValue(gSaSc, rcode, "TOT_REQ_CNT"), 0)
   mTotDirectAmt = Format_Money(SASDGetValue(gSaSc, rcode, "TOT_DIRECT_AMT"))
   mTotPastAmt = Format_Money(SASDGetValue(gSaSc, rcode, "TOT_PAST_AMT"))
   mTotAmt = Format_Money(SASDGetValue(gSaSc, rcode, "TOT_AMT"))
   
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
Dim strExportPrint As String
Dim pcol() As Long
Dim tmpDate As String
Dim strDate As String
Dim totalReqRemark As String
Dim oldReqname As String
Dim count As Long
Dim detailIndex As Long


'คำนวณผลรวมตามหน่วยงาน
Dim oldOrgId As String
Dim oldOrgCode As String
Dim oldOrgName As String
Dim sumDebitAmt As Double
Dim sumTotalDocAmt As Double
Dim sumTotalTaxAmt As Double
Dim sumTotalFineAmt As Double
Dim sumTotalReqAmt As Double

      C_HEAD_FILE_FORMAT = "^100|;"
      COLUMN_FORMAT = "^3|^3|^6|^4|^5|^6|^6|^8|^4|^9|^6|^6|^4|^4|^6|^7|^5|^!8;"
      COLUMN_FORMAT2 = "^3|^3|^6|^4|^5|^6|^6|^8|^4|^9|^6|^6|^4|^4|^6|^12|^0|^!8;"
      DETAIL_FORMAT = "^3|^3|^6|^4|^5|^6|^6|<8|^4|<9|>6|>6|>4|>4|>6|<7|^5|<!8;"
      SUM_ORG_FORMAT = "^0|^0|^0|^0|^0|^0|^0|<0|^0|>54|>6|>6|>4|>4|>6|<7|^5|<8;" '">53|>6|>6|>4|>4|>6|<6|^6|<6;"
                                                      
      SUMMARY_FORMAT = "<16|>10|<9|<65;"
      COLUMN_ADJUST = "0|0|0|0|0|0|0|0.9|0|0.85|0|0|0|0|0|0|0|0.85|;"

     With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 300
      .MarginRight = 300
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL - 2
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         .AutoRTF = False
         count = 1
         detailIndex = 1
         mLastPage = "N"
         
         oldOrgId = mCArray(1, COL.C_ORG_ID)
         oldOrgCode = mCArray(1, COL.C_ORG_CODE)
         oldOrgName = mCArray(1, COL.C_ORG_NAME)
         sumDebitAmt = 0
         sumTotalDocAmt = 0
         sumTotalTaxAmt = 0
         sumTotalFineAmt = 0
         sumTotalReqAmt = 0
         For i = 1 To mCArray.ItemCount
                If oldOrgId = mCArray(i, COL.C_ORG_ID) Then
                    'เก็บผลรวมของรายการที่มีสถานะปกติเท่านั้น รายการที่ยกเลิกไม่คิด
                    If mCArray(i, COL.C_STATUS) = "Y" Then
                        sumDebitAmt = sumDebitAmt + val(mCArray(i, COL.DEBIT_AMT))
                        sumTotalDocAmt = sumTotalDocAmt + val(mCArray(i, COL.TOTAL_DOC_AMT_NOVAT))
                        sumTotalTaxAmt = sumTotalTaxAmt + val(mCArray(i, COL.TOTAL_TAX_AMT))
                        sumTotalFineAmt = sumTotalFineAmt + val(mCArray(i, COL.TOTAL_FINE_AMT))
                        sumTotalReqAmt = sumTotalReqAmt + val(mCArray(i, COL.TOTAL_REQ_AMT))
                  End If
                  
                Else
                    'แสดง Record ผลรวมของหน่วยงาน
                    strprint = "|||||||||รวม " & oldOrgCode & " : " & oldOrgName & "|" & _
                                     Format_Money(str(sumDebitAmt)) & "|" & _
                                     Format_Money(str(sumTotalDocAmt)) & "|" & _
                                     Format_Money(str(sumTotalTaxAmt)) & "|" & _
                                     Format_Money(str(sumTotalFineAmt)) & "|" & _
                                     Format_Money(str(sumTotalReqAmt)) & "|||;"
                    Call CheckNewPage(mvsp, SUM_ORG_FORMAT, strprint)

                    .StartTable
                         Call .AddTable_MAdj(SUM_ORG_FORMAT, strprint, pcol(), "")
                         Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 18)
                     .EndTable
                      
                    'เก็บค่ารายการถัดไป เก็บเฉพาะรายการที่มีสถานะปกติเท่านั้น รายการที่ยกเลิกไม่คิด
                    If mCArray(i, COL.C_STATUS) = "Y" Then
                        sumDebitAmt = val(mCArray(i, COL.DEBIT_AMT))
                        sumTotalDocAmt = val(mCArray(i, COL.TOTAL_DOC_AMT_NOVAT))
                        sumTotalTaxAmt = val(mCArray(i, COL.TOTAL_TAX_AMT))
                        sumTotalFineAmt = val(mCArray(i, COL.TOTAL_FINE_AMT))
                        sumTotalReqAmt = val(mCArray(i, COL.TOTAL_REQ_AMT))
                    End If
                    
                    oldOrgCode = mCArray(i, COL.C_ORG_CODE)
                    oldOrgName = mCArray(i, COL.C_ORG_NAME)
                    
                End If
                
             'Render Record ปกติ
             strprint = mCArray(i, COL.SEQ_NO) & "|" & _
                              mCArray(i, COL.C_ORG_CODE) & "|" & _
                              mCArray(i, COL.REQ_NO) & "|" & _
                              mCArray(i, COL.Req_Type) & "|" & _
                              ThaiShortDate2(mCArray(i, COL.LOADED_DATE)) & "|" & _
                              mCArray(i, COL.SAP_R3_NO) & "|" & _
                              mCArray(i, COL.GFMIS_ACC_CODE) & "|" & _
                              mCArray(i, COL.GFMIS_ACC_NAME) & "|" & _
                              mCArray(i, COL.acc_code) & "|" & _
                              mCArray(i, COL.ACC_NAME) & "|" & _
                              Format_Money(mCArray(i, COL.DEBIT_AMT)) & "|" & _
                              Format_Money(mCArray(i, COL.TOTAL_DOC_AMT_NOVAT)) & "|" & _
                              Format_Money(mCArray(i, COL.TOTAL_TAX_AMT)) & "|" & _
                              Format_Money(mCArray(i, COL.TOTAL_FINE_AMT)) & "|" & _
                              Format_Money(mCArray(i, COL.TOTAL_REQ_AMT)) & "|" & _
                              mCArray(i, COL.doc_no) & "|" & _
                              ThaiShortDate2(mCArray(i, COL.DOC_DATE)) & "|" & _
                              mCArray(i, COL.REQ_NAME) & "|"
        
          Call CheckNewPage(mvsp, DETAIL_FORMAT, strprint, , COLUMN_ADJUST)

          .StartTable
'               Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pcol(), "||||||||0.95||0.95||||||0.95||0.95;")
               strExportPrint = strprint & IIf(mCArray(i, COL.C_STATUS) = "N", "ยกเลิก", "") & "|"
               Call .AddTable(DETAIL_FORMAT, "", strprint, pcol(), , , , , , , True, , , COLUMN_ADJUST, , , strExportPrint)

               If mCArray(i, COL.C_STATUS) = "N" And mParam("STATUS") <> "N" Then
                  Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 18)
               End If
            .EndTable
               
           count = count + 1
           oldOrgId = mCArray(i, COL.C_ORG_ID)
           
        Next i
                          
       'แสดง Record ผลรวมของหน่วยงาน
        strprint = "|||||||||รวม " & oldOrgCode & " : " & oldOrgName & "|" & _
                        Format_Money(str(sumDebitAmt)) & "|" & _
                        Format_Money(str(sumTotalDocAmt)) & "|" & _
                        Format_Money(str(sumTotalTaxAmt)) & "|" & _
                        Format_Money(str(sumTotalFineAmt)) & "|" & _
                        Format_Money(str(sumTotalReqAmt)) & "|||;"

        Call CheckNewPage(mvsp, SUM_ORG_FORMAT, strprint)

        .StartTable
             Call .AddTable_MAdj(SUM_ORG_FORMAT, strprint, pcol(), "")
             Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 18)
         .EndTable

      If mParam("STATUS") = "" Then
         .FontBold = G_FONTBOLDTOP
         .TableBorder = tbNone
          strprint = vbCrLf & "หมายเหตุ: รายการที่เป็นสีเทา หมายถึง รายการที่มีการยกเลิก" & "|;"
          Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
       End If
       
       .FreeLine
       
       mLastPage = "Y"
       .FontBold = G_FONTBOLDTOP
       .TableBorder = tbNone
      strprint = "รวมจำนวนรายการขอเบิก|" & mTotReqCnt & "|รายการ|;"
      Call .AddTable(SUMMARY_FORMAT, "", strprint, pcol())
      
      strprint = "รวมจำนวนเงินสุทธิ จ่ายตรงฯ|" & mTotDirectAmt & "|บาท|;"
      Call .AddTable(SUMMARY_FORMAT, "", strprint, pcol())
      
      strprint = "รวมจำนวนเงินสุทธิ จ่ายผ่าน|" & mTotPastAmt & "|บาท|;"
      Call .AddTable(SUMMARY_FORMAT, "", strprint, pcol())
      
      strprint = "รวมจำนวนเงินสุทธิ|" & mTotAmt & "|บาท|;"
      Call .AddTable(SUMMARY_FORMAT, "", strprint, pcol())
       
       isLastPage = True
       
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
   mvsp.CancelPrintFile = Not isLastPage
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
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
   
   With mvsp
      If .CurrentPage <> 1 Then
         .CancelPrintFile = True
      End If
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP

If mLastPage = "N" Then

      Call .AddTable("^100|;", "", "ทะเบียนคุมฏีกาเบิก|;", pcol())
      
      .StartTable
      Call .AddTable("^26|^48|>26|;", "", "|" & "" & "|วันที่พิมพ์ : " & GetServerUserDate(True) _
              & ";", pcol())
         
      Call .TableCell(False, tcFontBold, 1, 3)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
     
      'Call .AddTable("^100|;", "", mParam("ORG_NAME") & "|;", pcol())
      'Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      strDate = "เงื่อนไข :"
      If mParam("ORG_CODE_FR") <> gConstOrgFormat Then
        strDate = strDate & " หน่วยงาน " & _
              mParam("ORG_CODE_FR") & IIf(mParam("ORG_CODE_FR") = mParam("ORG_CODE_TO"), mParam("ORG_NAME_FR"), _
              " ถึง " & mParam("ORG_CODE_TO"))
      End If
      
      If mParam("FROM_REQ_DATE") <> gConstMskDate Then strDate = strDate & " วันที่ขอเบิก " & _
              mParam("FROM_REQ_DATE") & IIf(mParam("FROM_REQ_DATE") = mParam("TO_REQ_DATE"), "", _
              " ถึง " & mParam("TO_REQ_DATE"))
      If mParam("FROM_REQ_NO") <> "" Then strDate = strDate & " , เลขที่ฎีกา " & mParam( _
              "FROM_REQ_NO") & IIf(mParam("FROM_REQ_NO") = mParam("TO_REQ_NO"), "", " ถึง " & _
              mParam("TO_REQ_NO"))
      If mParam("FROM_DOC_DATE") <> gConstMskDate Then strDate = strDate & " , วันที่ใบสำคัญ " & _
              mParam("FROM_DOC_DATE") & IIf(mParam("FROM_DOC_DATE") = mParam("TO_DOC_DATE"), "", _
              " ถึง " & mParam("TO_DOC_DATE"))
      If mParam("STATUS") <> "" Then strDate = strDate & " , สถานะ " & IIf(mParam("STATUS") = _
              "Y", "ใช้งาน", " ยกเลิก ")
      If mParam("REQ_TYPE") <> "" Then strDate = strDate & ", ประเภท  " & mParam("REQ_TYPE_NAME")
      strDate = strDate & "|;"
      Call .AddTable("<100|;", "", strDate, pcol())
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

   Dim pcol() As Long
   Dim tbdTemp As TableBorderSettings
   Dim strprint  As String
   Dim strExportPrint As String
   Dim sTableHead As String
   Dim startY As Double

   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER - 2
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   '& vbNewLine & "ณ" & ThaiShortDate2(sLAST_DATE)
   startY = mvsp.currentY
        
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT2, 1, 18)
   strprint = "ลำดับที่|หน่วย" & vbCrLf & "งาน|เลขที่ฎีกา|ประ" & vbCrLf & "เภท|วันที่บันทึก" & vbNewLine & "เบิกเงิน|เลขที่" & _
           vbNewLine & "เอกสาร |รหัสบัญชี" & vbNewLine & "GFMIS|ชื่อรหัสบัญชี" & vbNewLine & _
           "GFMIS|รหัส" & vbNewLine & "บัญชี|ชื่อ" & vbNewLine & "บัญชี|จำนวนเงิน" & _
           vbNewLine & "ขอเบิก|มูลค่า" & vbNewLine & "สินค้า|ภาษี" & vbNewLine & _
           "หัก ณ|ค่าปรับ|จำนวนเงิน" & vbNewLine & "ที่ขอรับ|ใบสำคัญ||ชื่อผู้รับเงิน"
   
   strExportPrint = strprint & "|สถานะ"
   
   Call mvsp.AddTable(COLUMN_FORMAT2, "", strprint, pcol(), , , , , , , , , , , , , strExportPrint)
   
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT2, 16, 17)
   
   strprint = "||||ในระบบ|ตั้งเบิก (ขบ03)|||เงินทุน|เงินทุน||/บริการ|ที่จ่าย|||เลขที่|วันที่|"
   Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
   Call DrawLineVerticalSpecial(mvsp, pcol(), COLUMN_FORMAT2, 1, startY, mvsp.currentY)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

