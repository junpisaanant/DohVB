VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR203"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME As String = "รายงานสรุปใบเสร็จรับเงิน"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private SCREEN_ID As String
Private MODULE_NAME As String

Private pOrgCode As String
Private pOrgName As String

Dim strPrint As String
Dim pcol() As Long

Dim isLastPage As Boolean

Dim mMinRcpNo As String
Dim mMaxRcpNo  As String
Dim mRcpAmtY  As String
Dim mRcpAmtN  As String
Dim mTotalRcpAmt  As String
Dim mCntAll  As String
Dim mCntN  As String
Private bHaveTable As Boolean

Private Enum COL
   C_ORG_FULLCODE
   C_ORG_NAME
   C_DOC_DATE
   C_RCP_NO
   C_DEPENSER_NAME
   C_RCP_DESC
   C_PAY_TYPE
   C_RCP_AMT
   C_REF_DOC_NO
   C_PAYEE_NAME
   C_STATUS
   C_SEND_FLAG
   C_RCP_NO_START
   C_RCP_NO_END
   C_RCP_AMT_Y
   C_RCP_AMT_N
   C_CNT_N
   C_COUNT
End Enum

Private Sub Class_Initialize()
   On Error GoTo ErrHandle

   mblnPrintHeader = True
   mblnNewPage = True
   mblnBfooter = True
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
   On Error GoTo ErrHandle

   Call ClearParam
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
   On Error GoTo ErrHandle

   Call mParam.Add(varItem, strName)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
   err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
   'Set mcgrdArray = RHS

End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub clsReport_ClearParam()
   On Error GoTo ErrHandle

   Call ClearParam
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
   err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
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
   err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_Excel(RHS As Object)
   On Error GoTo ErrHandle

   Set mExcel = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
   On Error GoTo ErrHandle

   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
   On Error GoTo ErrHandle

   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
   On Error GoTo ErrHandle

   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
   On Error GoTo ErrHandle

   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
   On Error GoTo ErrHandle

   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errcode As Long) As Boolean
   On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   If Not Operate(errcode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
   On Error GoTo ErrHandle

   Prints = Operate(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
   On Error GoTo ErrHandle

   mvsp.CancelPrintFile = mvsp.SaveFile And Not isLastPage
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
      
'   mvsp.CancelPrintFile = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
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
   Dim sHeader1 As String
   Dim sHeader2 As String
   Dim sHeader3 As String
   
   With mvsp
      
      If .CurrentPage <> 1 Then
         .CancelPrintFile = True
      End If
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
            
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP

      HEAD_FORMAT = "<25|^50|>25;"
      
      If bHaveTable Then
         If mParam("MONTH") <> "" Then
            sHeader1 = TITLE_NAME & " ประจำเดือน " & mParam("MONTH") & " " & mParam("YEAR")
         Else
            sHeader1 = TITLE_NAME
         End If
         sHeader2 = "หน่วยงาน " & pOrgCode & " " & pOrgName
      Else
         sHeader1 = ""
         sHeader2 = ""
'         .FreeLine
      End If
      
'      .StartTable
'
'      If bHaveTable Then
'         sHeader2 = "หน่วยงาน " & pOrgCode & " " & pOrgName
'      Else
'         sHeader2 = ""
'      End If
         
'      strprint = strprint & "|วันที่พิมพ์: " & GetServerUserDate(True)
         
'      Call .AddTable(HEAD_FORMAT, "", strprint, pcol())
'      Call .TableCell(False, tcFontBold, 1, 3)
'      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
'      .EndTable

      Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<0|^100|>0;")
       
      
       .FontSize = G_FONTSIZETOP - 4
       .FontBold = False
       Call .FreeLine
      If bHaveTable Then
         strPrint = "เงื่อนไข: ปีงบประมาณ " & mParam("BUDGET_YEAR")
         
         If mParam("JR_BUDGET_YEAR") <> "" Then
            strPrint = strPrint & ", ปีงบประมาณที่ลงบัญชี " & mParam("JR_BUDGET_YEAR")
         End If
         
         strPrint = strPrint & "|"
         Call .AddTable("100|;", "", strPrint, pcol())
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
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
   On Error GoTo ErrHandle

   Dim pcol() As Long
   Dim tbdTemp As TableBorderSettings

   Dim sTableHead As String

   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = False
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   
   strPrint = "ลำดับที่|วันที่|เลขที่ใบเสร็จรับเงิน|รับเงินจาก|ชำระค่า|ชำระด้วย|จำนวนเงินที่ชำระ|เลขที่เอกสารอ้างอิง|ผู้รับเงิน|สถานะ"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol(), "")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errcode As Long) As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim RowCount As Long
   Dim pData(0 To COL.C_COUNT) As String
   Dim i As Long
   Dim strPrint As String
   Dim pcol() As Long
   Dim cls As clsPipeData

   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JR_BUDGET_YEAR", mParam("JR_BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YYYYMM", mParam("YYYYMM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", mParam("ORDER_BY")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_RepACCR203", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   '   mMinRcpNo = gSaSc.SASDGetValue(rcode, "RCP_NO_START")
   '   mMaxRcpNo = gSaSc.SASDGetValue(rcode, "RCP_NO_END")
   '   mRcpAmtY = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_AMT_Y"))
   '   mRcpAmtN = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_AMT_N"))
   '   mTotalRcpAmt = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_RCP_AMT"))
   '   mCntAll = gSaSc.SASDGetValue(rcode, "CNT_ALL")
   '   mCntN = gSaSc.SASDGetValue(rcode, "CNT_N")
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.C_ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_DOC_DATE, "RCP_DATE")
   Call cls.SetValue(COL.C_RCP_NO, "RCP_NO")
   Call cls.SetValue(COL.C_DEPENSER_NAME, "DISPENSER_NAME")
   Call cls.SetValue(COL.C_RCP_DESC, "RCP_DESC")
   Call cls.SetValue(COL.C_PAY_TYPE, "PAY_TYPE")
   Call cls.SetValue(COL.C_RCP_AMT, "RCP_AMT")
   Call cls.SetValue(COL.C_REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.C_PAYEE_NAME, "PAYEE_NAME")
   Call cls.SetValue(COL.C_STATUS, "STATUS")
   Call cls.SetValue(COL.C_SEND_FLAG, "SEND_FLAG")
   Call cls.SetValue(COL.C_RCP_NO_START, "RCP_NO_START")
   Call cls.SetValue(COL.C_RCP_NO_END, "RCP_NO_END")
   Call cls.SetValue(COL.C_RCP_AMT_Y, "RCP_AMT_Y")
   Call cls.SetValue(COL.C_RCP_AMT_N, "RCP_AMT_N")
   Call cls.SetValue(COL.C_CNT_N, "CNT_N")

   Call mArray.Init(COL.C_COUNT)
   For i = 0 To RowCount - 1
      If i = 0 Then
         pOrgCode = Format_Org(cls.GetValue(COL.C_ORG_FULLCODE))
         pOrgName = cls.GetValue(COL.C_ORG_NAME)
         pData(COL.C_ORG_FULLCODE) = pOrgCode
         pData(COL.C_ORG_NAME) = pOrgName
      Else
         pData(COL.C_ORG_FULLCODE) = Format_Org(cls.GetValue(COL.C_ORG_FULLCODE))
         pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      End If
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_RCP_NO) = cls.GetValue(COL.C_RCP_NO)
      pData(COL.C_DEPENSER_NAME) = cls.GetValue(COL.C_DEPENSER_NAME)
      pData(COL.C_RCP_DESC) = cls.GetValue(COL.C_RCP_DESC)
      pData(COL.C_PAY_TYPE) = cls.GetValue(COL.C_PAY_TYPE)
      pData(COL.C_RCP_AMT) = Format_Money(cls.GetValue(COL.C_RCP_AMT))
      pData(COL.C_REF_DOC_NO) = cls.GetValue(COL.C_REF_DOC_NO)
      pData(COL.C_PAYEE_NAME) = cls.GetValue(COL.C_PAYEE_NAME)
      pData(COL.C_STATUS) = cls.GetValue(COL.C_STATUS)
      pData(COL.C_SEND_FLAG) = cls.GetValue(COL.C_SEND_FLAG)
      pData(COL.C_RCP_NO_START) = cls.GetValue(COL.C_RCP_NO_START)
      pData(COL.C_RCP_NO_END) = cls.GetValue(COL.C_RCP_NO_END)
      pData(COL.C_RCP_AMT_Y) = Format_Money(cls.GetValue(COL.C_RCP_AMT_Y))
      pData(COL.C_RCP_AMT_N) = Format_Money(cls.GetValue(COL.C_RCP_AMT_N))
      pData(COL.C_CNT_N) = cls.GetValue(COL.C_CNT_N)
      
      mArray.Add pData
   Next i
 
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(errcode As Long) As Boolean
   On Error GoTo ErrHandle

   Dim i As Long
   Dim dblAmt As Double
   Dim strDetail As String
   Dim strDetail1 As String
   Dim strDetail2 As String
   Dim strDetail3 As String
   Dim dblTextHieght As Double
   Dim dblTextHieght1 As Double
   Dim dblTextHieght2 As Double
   Dim dblTextHieght3 As Double
   Dim dblDetailHieght As Double
   Dim status As String
   
   Dim newOrg As String
   Dim oldOrg As String
   Dim seqNo As Long
   
   Dim rec As Long

   'สำหรับคำนวณ
   Dim totRcpAmt As Double
         
   Operate = False
   With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = "^4|^7|^10|<11|<15|<14|>10|<10|<12|<7;"
      COLUMN_FORMAT = "^4|^7|^10|^11|^15|^14|^10|^10|^12|<7;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      '      If Not GetData(errcode) Then Exit Function
      Call GetData(errcode)
      
      '/////////////////////////////////StartDoc//////////////////////////////////////
      
      bHaveTable = True
      
      .StartDoc (True)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
            
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If
      
      seqNo = 0
      For i = 1 To mArray.ItemCount
         If i = mArray.ItemCount Then
            seqNo = seqNo + 0
         End If
         newOrg = mArray(i, COL.C_ORG_FULLCODE)
         pOrgCode = newOrg
         pOrgName = mArray(i, COL.C_ORG_NAME)
         
         If i = 1 Then
            oldOrg = newOrg
            mMinRcpNo = mArray(i, COL.C_RCP_NO_START)
            mMaxRcpNo = mArray(i, COL.C_RCP_NO_END)
            mRcpAmtY = mArray(i, COL.C_RCP_AMT_Y)
            mRcpAmtN = mArray(i, COL.C_RCP_AMT_N)
            mCntN = mArray(i, COL.C_CNT_N)
         End If
         
         seqNo = seqNo + 1
         status = mArray(i, COL.C_STATUS)
         If status = "" Then status = mArray(i, COL.C_SEND_FLAG)
         
         strDetail = seqNo & "|" & mArray(i, COL.C_DOC_DATE) & "|" & mArray(i, COL.C_RCP_NO) & "|" & _
            mArray(i, COL.C_DEPENSER_NAME) & "|" & mArray(i, COL.C_RCP_DESC) & "|" & _
            mArray(i, COL.C_PAY_TYPE) & "|" & mArray(i, COL.C_RCP_AMT) & "|" & _
            mArray(i, COL.C_REF_DOC_NO) & "|" & mArray(i, COL.C_PAYEE_NAME) & "|" & status
         
         dblAmt = dblAmt + CDbl(Unformat_Money(mArray(i, COL.C_RCP_AMT)))
         
         Call CalTable(mvsp, pcol, DETAIL_FORMAT, strDetail, dblDetailHieght)
         
         If oldOrg <> newOrg Then .NewPage
         
         rec = i + 1
         If rec <= mArray.ItemCount Or i = mArray.ItemCount Then
            If newOrg <> mArray(rec, COL.C_ORG_FULLCODE) Then
               mMinRcpNo = mArray(i, COL.C_RCP_NO_START)
               mMaxRcpNo = mArray(i, COL.C_RCP_NO_END)
               mRcpAmtY = mArray(i, COL.C_RCP_AMT_Y)
               mRcpAmtN = mArray(i, COL.C_RCP_AMT_N)
               mCntN = mArray(i, COL.C_CNT_N)
            
               .TableBorder = tbNone
               dblTextHieght = 0
               dblTextHieght1 = 0
               dblTextHieght2 = 0
               dblTextHieght3 = 0
               dblDetailHieght = 0
                  
               totRcpAmt = CDbl(Unformat_Money(mRcpAmtY)) + CDbl(Unformat_Money(mRcpAmtN))
                  
               If mParam("MONTH") <> "" Then
                  strDetail1 = "จำนวนใบเสร็จรับเงินที่ออกทั้งหมดในเดือน " & mParam("MONTH") & " " & mParam("YEAR") & " มีจำนวนทั้งสิ้น|" & seqNo & " ฉบับ|"
               Else
                  strDetail1 = "จำนวนใบเสร็จรับเงินที่ออกทั้งหมด มีจำนวนทั้งสิ้น|" & seqNo & " ฉบับ|"
               End If
                  
               strDetail1 = strDetail1 & "|รวมจำนวนเงินที่ออกใบเสร็จทั้งสิ้น|" & Format_Money(str(totRcpAmt)) & "  บาท|"
               Call CalTable(mvsp, pcol, "<32|>6|^6|<17|>14|^25;", strDetail, dblTextHieght1)
                  
               If mParam("MONTH") <> "" Then
                  strDetail2 = "จำนวนใบเสร็จรับเงินที่ยกเลิกในเดือน " & mParam("MONTH") & " " & mParam("YEAR") & " มีจำนวนทั้งสิ้น|" & mCntN & " ฉบับ|"
               Else
                  strDetail2 = "จำนวนใบเสร็จรับเงินที่ยกเลิก มีจำนวนทั้งสิ้น|" & mCntN & " ฉบับ|"
               End If
               strDetail2 = strDetail2 & "|รวมจำนวนเงินที่ยกเลิกใบเสร็จทั้งสิ้น|" & mRcpAmtN & "  บาท|"
               Call CalTable(mvsp, pcol, "<32|>6|^6|<17|>14|^25;", strDetail2, dblTextHieght2)
                  
               strDetail3 = "เลขที่ใบเสร็จรับเงินตั้งแต่เลขที่|" & mMinRcpNo & " - " & mMaxRcpNo & "|"
               strDetail3 = strDetail3 & "|รวมจำนวนเงินทั้งสิ้น|" & mRcpAmtY & "  บาท|"
               Call CalTable(mvsp, pcol, "<15|<23|^6|<17|>14|^25;", strDetail3, dblTextHieght3)
                  
               dblTextHieght = dblTextHieght1 + dblTextHieght2 + dblTextHieght3 + dblDetailHieght
               
               If (.currentY + dblTextHieght) > .PageHeight - .MarginBottom Then
                  bHaveTable = True
                  .NewPage
               End If
               
               .TableBorder = tbAll
               Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0|0|0|0.9|0.919|0.9097|0|0.97|0|0")
               
               .FreeLine
               .TableBorder = tbNone
               Call .AddTable_MAdj("<32|>6|^6|<17|>14|^25;", strDetail1, pcol, "")
               Call .AddTable_MAdj("<32|>6|^6|<17|>14|^25;", strDetail2, pcol, "")
               Call .AddTable_MAdj("<15|<23|^6|<17|>14|^25;", strDetail3, pcol, "")
               
               seqNo = 0
            Else
               .TableBorder = tbAll
               Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "0|0|0|0.9|0.919|0.9097|0|0.97|0|0")
            End If
         End If
         
         oldOrg = newOrg
      Next i
         
      isLastPage = True
         
      .EndDoc
      
      Call PrintOverlayPageNo(mvsp)
   End With
           
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function
