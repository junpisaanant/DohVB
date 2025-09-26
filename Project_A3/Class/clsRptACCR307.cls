VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR307"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR307"
Private Const SCREEN_ID = "ACCR307"
Private Const TITLE_NAME = "ทะเบียนคุมเช็ค / โอนเงิน"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT As String
Private COLUMN_FORMAT_TYPE_S As String
Private DETAIL_FORMAT_TYPE_S As String
Private ADJ_FORMAT_TYPE_S As String
Private COLUMN_FORMAT_TYPE_O As String
Private DETAIL_FORMAT_TYPE_O As String
Private ADJ_FORMAT_TYPE_O As String
Private FORMAT_SUMMARY As String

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
Private mBookBankType As String
Private isLastPage As Boolean
Private mblnPrintFileHeader As Boolean

Dim Rowcount As Long
Dim tmpi As Long
Dim tmphead As String

Private Enum COL
   RECORD_CNT
   BOOK_BANK_NO
   BOOK_BANK_NAME
   CHEQUE_NO
   CHEQUE_DATE
   SAP_R3_NO
   REQ_NO
   PAYEE
   EXP_NAME_ABBR
   BUDGET_TYPE
   CHEQUE_AMT
   status
   BOOK_BANK_TYPE
   CANCEL_REMARK
   DOC_TYPE
   count
End Enum

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    mblnPrintFileHeader = True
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
Dim Rowcount As Long

GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.Init(COL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_FR", DateDMY2YMD(mParam("CHEQUE_DATE_FR"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_TO", DateDMY2YMD(mParam("CHEQUE_DATE_TO"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO_FR", mParam("CHEQUE_NO_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO_TO", mParam("CHEQUE_NO_TO")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR307", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RECORD_CNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.BOOK_BANK_NO, "BOOK_BANK_NO")
   Call cls.SetValue(COL.BOOK_BANK_NAME, "BOOK_BANK_NAME")
   Call cls.SetValue(COL.BOOK_BANK_TYPE, "BOOK_BANK_TYPE")
   Call cls.SetValue(COL.CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(COL.CHEQUE_DATE, "CHEQUE_DATE")
   Call cls.SetValue(COL.SAP_R3_NO, "SAP_R3_NO")
   Call cls.SetValue(COL.REQ_NO, "REQ_NO")
   Call cls.SetValue(COL.PAYEE, "PAYEE")
   Call cls.SetValue(COL.EXP_NAME_ABBR, "EXP_NAME_ABBR")
   Call cls.SetValue(COL.BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(COL.CHEQUE_AMT, "CHEQUE_AMT")
   Call cls.SetValue(COL.status, "STATUS")
   Call cls.SetValue(COL.CANCEL_REMARK, "CANCEL_REMARK")
   Call cls.SetValue(COL.DOC_TYPE, "DOC_TYPE")
   
   'Output

   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.BOOK_BANK_NO) = cls.GetValue(COL.BOOK_BANK_NO)
      pData(COL.BOOK_BANK_NAME) = cls.GetValue(COL.BOOK_BANK_NAME)
      pData(COL.BOOK_BANK_TYPE) = cls.GetValue(COL.BOOK_BANK_TYPE)
      pData(COL.CHEQUE_NO) = cls.GetValue(COL.CHEQUE_NO)
      pData(COL.CHEQUE_DATE) = cls.GetValue(COL.CHEQUE_DATE)
      pData(COL.SAP_R3_NO) = cls.GetValue(COL.SAP_R3_NO)
      pData(COL.REQ_NO) = cls.GetValue(COL.REQ_NO)
      pData(COL.PAYEE) = cls.GetValue(COL.PAYEE)
      pData(COL.EXP_NAME_ABBR) = cls.GetValue(COL.EXP_NAME_ABBR)
      pData(COL.BUDGET_TYPE) = cls.GetValue(COL.BUDGET_TYPE)
      pData(COL.CHEQUE_AMT) = cls.GetValue(COL.CHEQUE_AMT)
      pData(COL.status) = cls.GetValue(COL.status)
      pData(COL.CANCEL_REMARK) = cls.GetValue(COL.CANCEL_REMARK)
      pData(COL.DOC_TYPE) = cls.GetValue(COL.DOC_TYPE)
      mCArray.Add pData
   Next i
   
   tmphead = mCArray(1, COL.BOOK_BANK_NAME) & " เลขที่บัญชี " & Format_BookBankNo(mCArray(1, COL.BOOK_BANK_NO))
   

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
Dim strPrint As String
Dim strprint2 As String
Dim pCol() As Long
Dim tmpBGtype As String
Dim strDate As String
Dim oldBookBankName As String
Dim count As Long
Dim cntBank As Long
Dim totalChequeAmt As Double
Dim totalBankAmt As Double
Dim tmpData As String
Dim cancelColNum As Integer
Dim Madj As String
Dim tbbSetting As TableBorderSettings
Dim sDocType As String
Dim tmpHeight As Double

Dim oldReqNo As String
Dim oldChequeNo  As String
Dim oldChequeDate  As String
Dim oldSapR3No  As String
Dim reqNo As String
Dim chequeNo  As String
Dim chequeDate  As String
Dim sapR3No  As String

      C_HEAD_FILE_FORMAT = "^100|;"
      'COLUMN_FORMAT = "^7|^8|^20|^9|^9|^9|^9|^9|^8|^12;"
      'COLUMN_FORMAT_TYPE_S = "^100|^78|^194|^90|^90|^90|^90|^90|^80|^98;"
      'DETAIL_FORMAT_TYPE_S = "^0|^100|^78|<194|<90|>90|>90|>90|^90|^80|<!98;"
      COLUMN_FORMAT_TYPE_S = "^110|^80|^180|^90|^90|^90|^90|^90|^80|^100;"
      DETAIL_FORMAT_TYPE_S = "^0|^110|^80|<180|<90|>90|>90|>90|^90|^80|<!100;"
      ADJ_FORMAT_TYPE_S = "|||0.89|||||||0.89"
      
      'COLUMN_FORMAT = "^7|^8|^15|^8|^8|^8|^8|^10|^8|^8|^12;"
      'COLUMN_FORMAT_TYPE_O = "^100|^78|^144|^80|^80|^80|^80|^100|^80|^80|^98;"
      'DETAIL_FORMAT_TYPE_O = "^0|^100|^78|<144|<80|>80|>80|>80|^100|^80|^80|<!98;"
      COLUMN_FORMAT_TYPE_O = "^110|^80|^130|^80|^85|^85|^85|^80|^80|^80|^105;"
      DETAIL_FORMAT_TYPE_O = "^0|^110|^80|<130|<80|>85|>85|>85|^80|^80|^80|<!105;"
      ADJ_FORMAT_TYPE_O = "|||0.89||||||||0.89"
      
      FORMAT_SUMMARY = "^0|<10|^10|<10|^10|<60|;"
      
      mBookBankType = mCArray(1, COL.BOOK_BANK_TYPE)

     With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .AutoRTF = False

      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 12 'G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         count = 0
         cntBank = 0
         totalChequeAmt = 0
         totalBankAmt = 0

         oldBookBankName = mCArray(1, COL.BOOK_BANK_NAME)
         For i = 1 To mCArray.ItemCount
            reqNo = mCArray(i, COL.REQ_NO)
            chequeNo = mCArray(i, COL.CHEQUE_NO)
            chequeDate = mCArray(i, COL.CHEQUE_DATE)
            sapR3No = mCArray(i, COL.SAP_R3_NO)

            mBookBankType = mCArray(i, COL.BOOK_BANK_TYPE)
            sDocType = ""
            If mCArray(i, COL.BOOK_BANK_TYPE) = BOOK_BANK_TYPE_S Then
               COLUMN_FORMAT = COLUMN_FORMAT_TYPE_S
               DETAIL_FORMAT = DETAIL_FORMAT_TYPE_S
               Madj = ADJ_FORMAT_TYPE_S
            Else
               COLUMN_FORMAT = COLUMN_FORMAT_TYPE_O
               DETAIL_FORMAT = DETAIL_FORMAT_TYPE_O
               Madj = ADJ_FORMAT_TYPE_O
            End If
      
            If mCArray(i, COL.DOC_TYPE) = "BO" Then
                 sDocType = "(Bank Online)"
                 totalBankAmt = totalBankAmt + val(mCArray(i, COL.CHEQUE_AMT))

               If (chequeNo <> oldChequeNo) Then
                  oldReqNo = mCArray(i, COL.REQ_NO)
                  oldChequeNo = mCArray(i, COL.CHEQUE_NO)
                  oldChequeDate = mCArray(i, COL.CHEQUE_DATE)
                  oldSapR3No = mCArray(i, COL.SAP_R3_NO)
                  cntBank = cntBank + 1
               Else
                  reqNo = ""
                  chequeNo = ""
                  chequeDate = ""
                  sapR3No = ""
               End If
                 
            Else
                count = count + 1
                If mCArray(i, COL.status) = "Y" Then totalChequeAmt = totalChequeAmt + val(mCArray(i, COL.CHEQUE_AMT))
            End If

            tmpBGtype = ""
            If InStr(1, mCArray(i, COL.BUDGET_TYPE), "P") > 0 Then tmpBGtype = "บุคลากร"
            If InStr(1, mCArray(i, COL.BUDGET_TYPE), "O") > 0 Then tmpBGtype = tmpBGtype & IIf(Len(tmpBGtype) > 0, ",", "") & "ดำเนินงาน"
            If InStr(1, mCArray(i, COL.BUDGET_TYPE), "I") > 0 Then tmpBGtype = tmpBGtype & IIf(Len(tmpBGtype) > 0, ",", "") & "ลงทุน"
            If InStr(1, mCArray(i, COL.BUDGET_TYPE), "E") > 0 Then tmpBGtype = tmpBGtype & IIf(Len(tmpBGtype) > 0, ",", "") & "รายจ่ายอื่น"
                        
            strPrint = chequeNo & vbCrLf & IIf(chequeDate <> "", ThaiShortDate2(chequeDate), "") & "|" & sapR3No & "|" & _
                        mCArray(i, COL.PAYEE) & "|" & tmpBGtype & "|" & "|" & _
                        Format_Money(mCArray(i, COL.CHEQUE_AMT)) & "|" & _
                        Format_Money(mCArray(i, COL.CHEQUE_AMT)) & "|" & _
                        "||"
                                   
            strprint2 = "|" & _
                        reqNo & "|" & mCArray(i, COL.EXP_NAME_ABBR) & "|" & sDocType & "|" & _
                        Format_Money(mCArray(i, COL.CHEQUE_AMT)) & "|" & _
                        "|-|" & "||"
                        
            If Not mCArray(i, COL.BOOK_BANK_TYPE) = BOOK_BANK_TYPE_S Then
               strPrint = strPrint & "|"
               strprint2 = strprint2 & "|"
               
               cancelColNum = 12
            Else
               cancelColNum = 11
            End If
            
            strPrint = strPrint & mCArray(i, COL.CANCEL_REMARK) & ";"
            strprint2 = strprint2 & ";"
            
            tmpHeight = 0
            Call CalTable(mvsp, pCol(), DETAIL_FORMAT, "|" & strPrint, tmpHeight)
            Call CalTable(mvsp, pCol(), DETAIL_FORMAT, "|" & strprint2, tmpHeight)
            If (.currentY + tmpHeight) > .PageHeightBeforeNewPage Then
               .NewPage
            End If
            
            .StartTable
               If (.CurrentPage = 3) Then
                  count = count + 0
                  cntBank = cntBank + 0
               End If
               
               tmpData = strPrint
               
               .ForceExportData = False
               Call .AddTable_MAdj(DETAIL_FORMAT, "|" & strPrint, pCol(), Madj)
               .ForceExportData = True
               
               strPrint = Format_BookBankNo(mCArray(i, COL.BOOK_BANK_NO)) & "|" & tmpData & "|"
               .ForcePrintData = False
               Call .AddTable(DETAIL_FORMAT, "", strPrint, pCol())
               .ForcePrintData = True
               
               tmpData = strprint2
               
               .ForceExportData = False
               Call .AddTable_MAdj(DETAIL_FORMAT, "|" & strprint2, pCol(), Madj)
               .ForceExportData = True
               
               strprint2 = "|" & tmpData
               .ForcePrintData = False
               Call .AddTable(DETAIL_FORMAT, "", strprint2, pCol())
               .ForcePrintData = True

               Call .TableCell(2, tcRowSpan, 1, 2, 2, 2)
               Call .TableCell(2, tcRowSpan, 1, cancelColNum, 2, cancelColNum)
            
            .EndTable
            
            
            If mCArray(i, COL.BOOK_BANK_NO) <> mCArray(i + 1, COL.BOOK_BANK_NO) And mCArray(i + 1, COL.BOOK_BANK_NO) <> "" Then
               '.FreeLine
               tbbSetting = .TableBorder
               .TableBorder = tbNone
'               Call .AddExportCol(" |")
               Call .AddTable_MAdj(FORMAT_SUMMARY, "|รวมเช็ค|" & Format_Number(count, 0, True) & "|ฉบับ เป็นเงิน|" & Format_Number(totalChequeAmt) & "|บาท", pCol(), "")
               Call .AddTable_MAdj(FORMAT_SUMMARY, "|รวมโอนเงิน|" & Format_Number(cntBank, 0, True) & "|ครั้ง เป็นเงิน|" & Format_Number(totalBankAmt) & "|บาท", pCol(), "")
               totalChequeAmt = totalChequeAmt + totalBankAmt
               Call .AddTable_MAdj(FORMAT_SUMMARY, "|รวมเป็นเงินทั้งสิ้น|||" & Format_Number(totalChequeAmt) & "|บาท", pCol(), "")

               .TableBorder = tbColumns
               tmphead = mCArray(i + 1, COL.BOOK_BANK_NAME) & " เลขที่บัญชี " & Format_BookBankNo(mCArray(i + 1, COL.BOOK_BANK_NO))
               count = 0
               cntBank = 0
               totalChequeAmt = 0
               totalBankAmt = 0
               
               mBookBankType = mCArray(i + 1, COL.BOOK_BANK_TYPE)
               If mBookBankType = BOOK_BANK_TYPE_S Then
                  COLUMN_FORMAT = COLUMN_FORMAT_TYPE_S
                  DETAIL_FORMAT = DETAIL_FORMAT_TYPE_S
                  Madj = ADJ_FORMAT_TYPE_S
               Else
                  COLUMN_FORMAT = COLUMN_FORMAT_TYPE_O
                  DETAIL_FORMAT = DETAIL_FORMAT_TYPE_O
                  Madj = ADJ_FORMAT_TYPE_O
               End If

               mblnPrintFileHeader = True

               .TableBorder = tbbSetting
               .NewPage
            End If

             mblnPrintFileHeader = False

        Next i
         '.FreeLine
         .TableBorder = tbNone
         
'         Call .AddExportCol(" |")
         Call .AddTable_MAdj(FORMAT_SUMMARY, "|รวมเช็ค|" & Format_Number(count, 0, True) & "|ฉบับ เป็นเงิน|" & Format_Number(totalChequeAmt) & "|บาท", pCol(), "")
         Call .AddTable_MAdj(FORMAT_SUMMARY, "|รวมโอนเงิน|" & Format_Number(cntBank, 0, True) & "|ครั้ง เป็นเงิน|" & Format_Number(totalBankAmt) & "|บาท", pCol(), "")
         totalChequeAmt = totalChequeAmt + totalBankAmt
         Call .AddTable_MAdj(FORMAT_SUMMARY, "|รวมเป็นเงินทั้งสิ้น|||" & Format_Number(totalChequeAmt) & "|บาท", pCol(), "")
         
         .TableBorder = tbColumns
         tmphead = mCArray(i + 1, COL.BOOK_BANK_NAME) & " เลขที่บัญชี " & Format_BookBankNo(mCArray(i + 1, COL.BOOK_BANK_NO))
         count = 0
         cntBank = 0
         totalChequeAmt = 0
         totalBankAmt = 0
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
   If Not mblnPrintFileHeader Then mvsp.CancelPrintFile = Not isLastPage
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
   If mblnPrintFileHeader Then mvsp.FreeLine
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
   Dim pCol() As Long
   Dim strFormat As String
   Dim tmpstr As String
   
   
   With mvsp
   
      If .CurrentPage <> 1 Then
         '.CancelPrintFile = True
      End If
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP

      tmpstr = ""
      If mParam("CHEQUE_DATE_TO") <> "" And mParam("CHEQUE_DATE_TO") <> mParam("CHEQUE_DATE_FR") Then
            tmpstr = " ถึง " & ThaiLongDate(DateDMY2YMD(mParam("CHEQUE_DATE_TO")))
      Else
      
      End If
      
      Call .AddTable("^100|;", "", "ทะเบียนคุมเช็ค / โอนเงิน" & "|;", pCol())
      Call .AddTable("^100|;", "", tmphead & "|;", pCol())
            
      .StartTable
         Call .AddTable("^25|^50|>25|;", "", "|ประจำวันที่ " & ThaiLongDate(DateDMY2YMD(mParam("CHEQUE_DATE_FR"))) & tmpstr & "|วันที่พิมพ์" & GetServerUserDate(True) & ";", pCol())

         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
     
      Call .AddTable("^100|;", "", mParam("ORG_NAME") & "|;", pCol())
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = G_FONTBOLDDETAIL
      Call .FreeLine
      
      If mParam("CHEQUE_NO_FR") <> "" Then
        tmpstr = ""
        If mParam("CHEQUE_NO_TO") <> "" And mParam("CHEQUE_NO_TO") <> mParam("CHEQUE_NO_FR") Then
              tmpstr = " ถึง " & mParam("CHEQUE_NO_TO")
        End If
        Call .AddTable("<100|;", "", "เงื่อนไข :  เลขที่เช็ค " & mParam("CHEQUE_NO_FR") & tmpstr & "|;", pCol())
      End If
      
      Call PrintHeader(mBookBankType)
      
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

Private Sub PrintHeader(ByVal pBookBankType As String)
On Error GoTo ErrHandle

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim strPrint  As String
Dim sTableHead As String

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   
   If mBookBankType = BOOK_BANK_TYPE_S Then
        COLUMN_FORMAT = COLUMN_FORMAT_TYPE_S
   Else
        COLUMN_FORMAT = COLUMN_FORMAT_TYPE_O
   End If
   
   strPrint = "เลขที่เช็ค/" & vbNewLine & "Cus Ref./" & vbNewLine & "วันที่เช็ค/" & vbNewLine & "Debit Date|"
   strPrint = strPrint & vbNewLine & "เลขที่เอกสาร / " & vbNewLine & "เลขที่ฎีกา|" & vbNewLine & "รายการ|" & vbNewLine & "งบรายจ่าย|"
   strPrint = strPrint & vbNewLine & "จ่าย / โอนเงิน|" & vbNewLine & "รับ|" & vbNewLine & "คงเหลือ|" & vbNewLine & "หัวหน้างาน /" & vbNewLine & "Maker|"
    
   If pBookBankType = BOOK_BANK_TYPE_S Then
      'strprint = "เลขที่เช็ค/" & vbNewLine & "วันที่เช็ค|เลขที่เอกสาร / " & vbNewLine & "เลขที่ฎีกา|รายการ|งบรายจ่าย|จ่าย|รับ|คงเหลือ|หัวหน้างาน|ผู้สั่งจ่าย|หมายเหตุการยกเลิกเช็ค;"
   Else
      strPrint = strPrint & vbNewLine & "ผู้ร่วมสั่งจ่าย|"
      'strprint = "เลขที่เช็ค/" & vbNewLine & "วันที่เช็ค|เลขที่เอกสาร / " & vbNewLine & "เลขที่ฎีกา|รายการ|งบรายจ่าย|จ่าย|รับ|คงเหลือ|หัวหน้างาน|ผู้ร่วมสั่งจ่าย|ผู้สั่งจ่าย|หมายเหตุการยกเลิกเช็ค;"
   End If
   
   strPrint = strPrint & vbNewLine & "ผู้สั่งจ่าย / Authorize|" & vbNewLine & "หมายเหตุการยกเลิก" & vbNewLine & "เช็ค;"
   
   Call mvsp.AddExportCol("เลขที่บัญชี|")
   Call mvsp.AddTable(COLUMN_FORMAT, "", strPrint, pCol())
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub




