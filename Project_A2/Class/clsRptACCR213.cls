VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR213"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME As String = "รายงานสรุปใบแจ้งเตือนการค้างชำระค่าเช่าเครื่องจักรกล"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT  As String
Private DETAIL_FORMAT_SUM  As String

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
Dim strPrint As String
Dim pcol() As Long
Dim tmpRenterCode As String

Dim isLastPage As Boolean

Private Enum COL
   C_PUR_INV_NO
   C_PUR_INV_DATE
   C_DOC_NO
   C_DOC_DATE
   C_RENT_ORG_NAME
   C_RENTER_NAME
   C_REF_INV_NO
   C_REF_DOC_NO
   C_REF_DOC_DATE
   C_INV_AMT
   C_SEND_AMT
   C_REMAIN_AMT
   C_REPLY_DOC_NO
   C_REPLY_DOC_DATE
   C_REPLY_REASON
   C_W_REMAIN_AMT
   C_C_REMAIN_AMT
   C_V_REMAIN_AMT
   C_O_REMAIN_AMT
   C_S_REMAIN_AMT
   C_VAT_REMAIN_AMT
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

      sHeader1 = TITLE_NAME
      sHeader2 = ""
      sHeader3 = ""
      Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<25|^50|>25;")

      
'      HEAD_FORMAT = "<25|^50|>25;"
         
'      Call .AddTable(HEAD_FORMAT, "", "|" & TITLE_NAME & "|", pcol())
      
'      .FontBold = False
'      .FontSize = G_FONTSIZEPAGEDATE
'      strPrint = strPrint & "||วันที่พิมพ์: " & GetServerUserDate(True)
'
'      Call .AddTable(HEAD_FORMAT, "", strPrint, pcol())
            
      .FontSize = G_FONTSIZETOP - 4
      .FreeLine
      strPrint = "เงื่อนไข: ปีงบประมาณ " & mParam("BUDGET_YEAR")
      
      If mParam("RENT_ORG_ID") <> "" Then
         strPrint = strPrint & ", ผู้ให้เช่า " & mParam("RENT_ORG_CODE") & " " & mParam("RENT_ORG_NAME")
      End If
      
      If mParam("RENTER_TYPE") <> "" Then
         strPrint = strPrint & ", ประเภทผู้เช่า " & mParam("RENTER_TYPE_NAME")
      End If
      
      If mParam("RENTER_ID") <> "" Then
         strPrint = strPrint & ", ผู้เช่า " & mParam("RENTER_CODE") & " " & mParam("RENTER_NAME")
      End If
      
      If mParam("PURSUE_DATE_FR") <> gConstMskDate Then
         strPrint = strPrint & ", วันที่เอกสาร " & mParam("PURSUE_DATE_FR")
         If mParam("PURSUE_DATE_FR") <> mParam("PURSUE_DATE_TO") Then
            strPrint = strPrint & " ถึง " & mParam("PURSUE_DATE_TO")
         End If
      End If
      
            
      strPrint = strPrint & "|"
      
      Call .AddTable("100|;", "", strPrint, pcol())
      
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

      .CancelPrintFile = False
   
   End With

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
Dim dblTmpY As Double
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   
   dblTmpY = mvsp.currentY
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 12)
   
   strPrint = "||||||รายละเอียดการค้างชำระ|||||"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strPrint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 7, 12)
   
   strPrint = "วันที่เอกสาร|เลขที่เอกสาร|เลขที่หนังสือ|ลงวันที่|หน่วยงานผู้ให้เช่า|ผู้เช่า|" & _
                     "ใบแจ้งหนี้ / เพิ่มหนี้|เลขที่หนังสือ|ลงวันที่|จำนวนเงิน|รับเงินจาก|จำนวนเงิน"
                     
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol, "")
   
   strPrint = "||||||เลขที่|||ที่แจ้งหนี้|กรมบัญชีกลาง|ที่ค้างชำระ"
                     
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pcol, "")
   
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 12)
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 1, dblTmpY, mvsp.currentY)
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 13, dblTmpY, mvsp.currentY)
   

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
   
   If mParam("RENT_ORG_ID") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", mParam("RENT_ORG_ID")) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("RENTER_TYPE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", mParam("RENTER_TYPE")) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("RENTER_ID") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", mParam("RENTER_ID")) Then GoTo BEFORE_EXIT
   End If

   If mParam("PURSUE_DATE_FR") <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "PURSUE_DATE_FR", DateDMY2YMD(mParam("PURSUE_DATE_FR"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PURSUE_DATE_TO", DateDMY2YMD(mParam("PURSUE_DATE_TO"))) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "A2_RepACCR213", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Call mArray.Init(COL.C_COUNT)

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.C_PUR_INV_NO, "PUR_INV_NO")
   Call cls.SetValue(COL.C_PUR_INV_DATE, "PUR_INV_DATE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(COL.C_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL.C_REF_INV_NO, "REF_INV_NO")
   Call cls.SetValue(COL.C_REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.C_REF_DOC_DATE, "REF_DOC_DATE")
   Call cls.SetValue(COL.C_INV_AMT, "INV_AMT")
   Call cls.SetValue(COL.C_SEND_AMT, "SEND_AMT")
   Call cls.SetValue(COL.C_REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(COL.C_REPLY_DOC_NO, "REPLY_DOC_NO")
   Call cls.SetValue(COL.C_REPLY_DOC_DATE, "REPLY_DOC_DATE")
   Call cls.SetValue(COL.C_REPLY_REASON, "REPLY_REASON")
   Call cls.SetValue(COL.C_W_REMAIN_AMT, "W_REMAIN_AMT")
   Call cls.SetValue(COL.C_C_REMAIN_AMT, "C_REMAIN_AMT")
   Call cls.SetValue(COL.C_V_REMAIN_AMT, "V_REMAIN_AMT")
   Call cls.SetValue(COL.C_O_REMAIN_AMT, "O_REMAIN_AMT")
   Call cls.SetValue(COL.C_S_REMAIN_AMT, "S_REMAIN_AMT")
   Call cls.SetValue(COL.C_VAT_REMAIN_AMT, "VAT_REMAIN_AMT")

   For i = 1 To RowCount

      pData(COL.C_PUR_INV_NO) = cls.GetValue(COL.C_PUR_INV_NO)
      pData(COL.C_PUR_INV_DATE) = ThaiDate(cls.GetValue(COL.C_PUR_INV_DATE))
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_RENT_ORG_NAME) = cls.GetValue(COL.C_RENT_ORG_NAME)
      pData(COL.C_RENTER_NAME) = cls.GetValue(COL.C_RENTER_NAME)
      pData(COL.C_REF_INV_NO) = cls.GetValue(COL.C_REF_INV_NO)
      pData(COL.C_REF_DOC_NO) = cls.GetValue(COL.C_REF_DOC_NO)
      pData(COL.C_REF_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_REF_DOC_DATE))
      pData(COL.C_INV_AMT) = Format_Money(cls.GetValue(COL.C_INV_AMT))
      pData(COL.C_SEND_AMT) = Format_Money(cls.GetValue(COL.C_SEND_AMT))
      pData(COL.C_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_REMAIN_AMT))
      pData(COL.C_REPLY_DOC_NO) = cls.GetValue(COL.C_REPLY_DOC_NO)
      pData(COL.C_REPLY_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_REPLY_DOC_DATE))
      pData(COL.C_REPLY_REASON) = cls.GetValue(COL.C_REPLY_REASON)
      pData(COL.C_W_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_W_REMAIN_AMT))
      pData(COL.C_C_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_C_REMAIN_AMT))
      pData(COL.C_V_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_V_REMAIN_AMT))
      pData(COL.C_O_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_O_REMAIN_AMT))
      pData(COL.C_S_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_S_REMAIN_AMT))
      pData(COL.C_VAT_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_VAT_REMAIN_AMT))
      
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

Dim dblTextHieght As Double
Dim dblTmpY As Double
Dim startTmpY As Double
Dim dblTmpY2 As Double

Dim strDetail As String
Dim strTmpNo As String

Dim dblInvAmt As Double
Dim dblSendAmt As Double
Dim dblRemainAmt As Double

   Operate = False
      With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = "^7|^9|<8|^7|<11|<10|^10|<9|^7|>7|>8|>7;"
      DETAIL_FORMAT_SUM = "^0|^0|^0|^0|^0|^0|^0|^0|>78|>7|>8|>7;"
      COLUMN_FORMAT = "^7|^9|^8|^7|^11|^10|^10|^9|^7|^7|^8|^7;"
      COLUMN_FORMAT2 = "^7|^9|^8|^7|^11|^10|^48|^0|^0|^0|^0|^0;"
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

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbColumns
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If
            
        startTmpY = .currentY
        
         For i = 1 To mArray.ItemCount
            .FontBold = False
            
            dblTmpY = .currentY
            
            If strTmpNo <> mArray(i, COL.C_PUR_INV_NO) Then
                     strDetail = mArray(i, COL.C_PUR_INV_DATE) & "|" & mArray(i, COL.C_PUR_INV_NO) & "|" & _
                                        mArray(i, COL.C_DOC_NO) & "|" & mArray(i, COL.C_DOC_DATE) & "|" & _
                                        mArray(i, COL.C_RENT_ORG_NAME) & "|" & mArray(i, COL.C_RENTER_NAME) & "|" & _
                                        mArray(i, COL.C_REF_INV_NO) & "|" & mArray(i, COL.C_REF_DOC_NO) & "|" & _
                                        mArray(i, COL.C_REF_DOC_DATE) & "|" & mArray(i, COL.C_INV_AMT) & "|" & _
                                        mArray(i, COL.C_SEND_AMT) & "|" & mArray(i, COL.C_REMAIN_AMT)
                     
                     dblInvAmt = CDbl(Unformat_Money(mArray(i, COL.C_INV_AMT)))
                     dblSendAmt = CDbl(Unformat_Money(mArray(i, COL.C_SEND_AMT)))
                     dblRemainAmt = CDbl(Unformat_Money(mArray(i, COL.C_REMAIN_AMT)))
               
            Else
                    strDetail = "||||||" & mArray(i, COL.C_REF_INV_NO) & "|" & mArray(i, COL.C_REF_DOC_NO) & "|" & _
                                      mArray(i, COL.C_REF_DOC_DATE) & "|" & mArray(i, COL.C_INV_AMT) & "|" & _
                                      mArray(i, COL.C_SEND_AMT) & "|" & mArray(i, COL.C_REMAIN_AMT)
               
                   dblInvAmt = dblInvAmt + CDbl(Unformat_Money(mArray(i, COL.C_INV_AMT)))
                   dblSendAmt = dblSendAmt + CDbl(Unformat_Money(mArray(i, COL.C_SEND_AMT)))
                   dblRemainAmt = dblRemainAmt + CDbl(Unformat_Money(mArray(i, COL.C_REMAIN_AMT)))

            End If
            
            strTmpNo = mArray(i, COL.C_PUR_INV_NO)
            dblTextHieght = 0
            Call CalTable(mvsp, pcol, DETAIL_FORMAT, strDetail, dblTextHieght)
            If (strTmpNo <> mArray(i + 1, COL.C_PUR_INV_NO)) And (.currentY + (dblTextHieght * 2)) > (.PageHeight - .MarginBottom) Then
                  dblTmpY = startTmpY
                  .currentY = startTmpY
                  .NewPage
            End If
            
            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "||0.9||0.9|0.9||||||")
            Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 7, 12)
            Call DrawLineVerticalSpecial(mvsp, pcol, DETAIL_FORMAT, 1, dblTmpY, .currentY)
            Call DrawLineVerticalSpecial(mvsp, pcol, DETAIL_FORMAT, 13, dblTmpY, .currentY)
'
            If strTmpNo <> mArray(i + 1, COL.C_PUR_INV_NO) Then
               .FontBold = True
               dblTmpY = .currentY
               
               strDetail = "||||||||รวม|" & Format_Money(str(dblInvAmt)) & "|" & _
                                 Format_Money(str(dblSendAmt)) & "|" & Format_Money(str(dblRemainAmt))
               
               
            Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
               .StartTable
                  
                  Call .AddTable_MAdj(DETAIL_FORMAT_SUM, strDetail, pcol, "|||||||||||")
'                  Call .TableCell(True, tcFontBold, 1, 4)
                  Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 12)
               .EndTable

               dblTmpY2 = .currentY
               .currentY = dblTmpY
               Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT_SUM, 1, 12)
               .currentY = dblTmpY2
               Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 1, 12)
               Call DrawLineVerticalSpecial(mvsp, pcol, DETAIL_FORMAT, 1, dblTmpY, .currentY)
               Call DrawLineVerticalSpecial(mvsp, pcol, DETAIL_FORMAT, 13, dblTmpY, .currentY)
               
            End If
            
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


