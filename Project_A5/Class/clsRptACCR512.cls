VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR512"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME As String = "รายงานแบบ EF19 (แยกประเภททั่วไป)"
Private Const C_ORIENTATION = orPortrait

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2 As String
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
Dim strprint As String
Dim pcol() As Long
Dim OldEQTypeCode As String
Dim OldRentCode As String

Private Enum col
   C_JOURNAL_YEAR
   C_JOURNAL_MONTH
   C_JOURNAL_DAY
   C_JOURNAL_NO
   C_ACC_NAME
   C_DR_AMT
   C_CR_AMT
   C_BALANCE_AMT
   C_SEQ_NO
   C_DATA_GROUP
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

   Set mArray = New CgrdArray
   If Not Operate(errcode) Then
      Previews = False
   Else
      Previews = True
   End If


   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle


'      Call PrintFooterGlobal(mvsp, SCREEN_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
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
   With mvsp


      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub

      ' ======= Default Report Head  ================

      .TableBorder = tbNone

      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP

      HEAD_FORMAT = "<20|^60|>!8|^!12;"
      
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!88|^!12|;", 2, 2)
      
      .StartTable
         Call .AddTable(HEAD_FORMAT, "", "|" & EF_HEADER & "||แบบ EF19", pcol())
         Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 4)
      .EndTable
      
      Call DrawLineHorizonSpecial(mvsp, pcol(), "!88|^!12|;", 2, 2)
      
      strDate = "วันที่พิมพ์ : " & GetServerUserDate(True)
      .StartTable
        HEAD_FORMAT = "<25|^50|>25;"
        'Call .AddTable(HEAD_FORMAT, "", "|แยกประเภททั่วไป|", pcol())
        Call .AddTable_MAdj(HEAD_FORMAT, "|แยกประเภททั่วไป|" & strDate & ";", pcol(), "0|0|1.6|;")
        
        Call .TableCell(False, tcFontBold, 1, 3)
        Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
        Call .TableCell(taRightMiddle, tcAlign, 1, 3)
      .EndTable

      Call .FreeLine

      Call PrintHeader

      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold


   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim pcol() As Long
Dim tbdTemp As TableBorderSettings

Dim sTableHead As String
Dim dblTmpCurY As Double

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub

   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbNone
   
   HEAD_FORMAT = "^7|>7|^46|>10|^30;"
   strprint = "|ชื่อบัญชี|" & mParam("ACC_NAME") & "|เลขที่บัญชี|" & mParam("ACC_CODE")
   Call mvsp.AddTable_MAdj(HEAD_FORMAT, strprint, pcol, "")
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 3)
   Call DrawUnderline(mvsp, "S", HEAD_FORMAT, 5)
   
   mvsp.FreeLine
   
   mvsp.TableBorder = tbColumns
   
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 7)
   dblTmpCurY = mvsp.currentY
   strprint = "ปี||เลขที่เอกสาร|ชื่อบัญชีอ้างอิง|เดบิต|เครดิต|ยอดคงเหลือ"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 1)
   
   strprint = "เดือน|วัน|||||"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strprint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 7)
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 1, dblTmpCurY, mvsp.currentY)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim RowCount As Long
Dim pData(0 To col.C_COUNT) As String
Dim i As Long
Dim strprint As String
Dim pcol() As Long
Dim cls As clsPipeData

   GetData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEQ_NO_FR", mParam("SEQ_NO_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEQ_NO_TO", mParam("SEQ_NO_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_ID", mParam("ACC_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_BG_FLAG", mParam("CLOSE_BG_FLAG")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A5_RepACCR512", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "REC_COUNT"))

   Call mArray.Init(col.C_COUNT)
   For i = 0 To RowCount - 1
      pData(col.C_JOURNAL_YEAR) = gSaSc.SASDGetValue(rcode, "JOURNAL_YEAR[" & i & "]")
      pData(col.C_JOURNAL_MONTH) = gSaSc.SASDGetValue(rcode, "JOURNAL_MONTH[" & i & "]")
      pData(col.C_JOURNAL_DAY) = val(gSaSc.SASDGetValue(rcode, "JOURNAL_DAY[" & i & "]"))
      pData(col.C_JOURNAL_NO) = gSaSc.SASDGetValue(rcode, "JOURNAL_NO[" & i & "]")
      pData(col.C_ACC_NAME) = gSaSc.SASDGetValue(rcode, "ACC_NAME[" & i & "]")
      pData(col.C_DR_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "DR_AMT[" & i & "]"))
      pData(col.C_CR_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "CR_AMT[" & i & "]"))
      pData(col.C_BALANCE_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "BALANCE_AMT[" & i & "]"))
      pData(col.C_SEQ_NO) = gSaSc.SASDGetValue(rcode, "SEQ_NO[" & i & "]")
      pData(col.C_DATA_GROUP) = gSaSc.SASDGetValue(rcode, "DATA_GROUP[" & i & "]")
      
      If pData(col.C_JOURNAL_MONTH) <> "" Then
         pData(col.C_JOURNAL_MONTH) = ShortMonthTH(pData(col.C_JOURNAL_MONTH))
      End If
      
      mArray.Add pData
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

Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim dblTextHieght As Double
Dim strDetail As String
Dim strTmpMonth As String
Dim oldSeqNo As String

   Operate = False
      With mvsp
      HEAD_FORMAT = "<5|<5|^50|<10|^30;"
      DETAIL_FORMAT = "^6|^4|<16|<32|>14|>14|>14;"
      COLUMN_FORMAT = "^10|^0|^16|^32|^14|^14|^!14;"
      COLUMN_FORMAT2 = "^6|^4|^16|^32|^14|^14|^!14;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      
      Call GetData(errcode)

'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If

     oldSeqNo = mArray(1, col.C_SEQ_NO)
    
      For i = 1 To mArray.ItemCount
          '=== New Page When Seq No Change   ===
          If (oldSeqNo <> mArray(i, col.C_SEQ_NO)) Then
                dblTextHieght = 0
               strDetail = "|||||||"
               Call CalTable(mvsp, pcol, DETAIL_FORMAT, strDetail, dblTextHieght)
               Do While (.currentY + (dblTextHieght * 2)) < (.PageHeight - .MarginBottom - (dblTextHieght * 4))
                     Call .AddTable(DETAIL_FORMAT, "", strDetail, pcol)
               Loop
            
               .FreeLine
               .FontBold = G_FONTBOLDTOP
               .TableBorder = tbNone
               
               strDetail = "|ผู้จัดทำ||ผู้ตรวจสอบ||"
               Call .AddTable_MAdj("^10|>10|^29|>12|^29|^10;", strDetail, pcol, "")
               Call DrawUnderline(mvsp, "S", "^10|>10|^29|>12|^29|^10;", 3)
               Call DrawUnderline(mvsp, "S", "^10|>10|^29|>12|^29|^10;", 5)
          
                .NewPage
                
                .FontName = G_FONTNAMEDETAIL
                .FontSize = G_FONTSIZEDETAIL
                .FontBold = G_FONTBOLDDETAIL
                .TableBorder = tbAll
          End If
          
          '=== Draw Detail Data ===
            If mArray(i, col.C_DATA_GROUP) = "01" Then
               .StartTable
                  strDetail = mArray(i + 1, col.C_JOURNAL_YEAR) & "|||" & mArray(i, col.C_ACC_NAME) & "|" & mArray(i, col.C_DR_AMT) & "|" & mArray(i, col.C_CR_AMT) & "|" & mArray(i, col.C_BALANCE_AMT)
                  Call .AddTable_MAdj("^6|^4|<16|>32|>14|>14|>14;", strDetail, pcol, "")
                  Call .TableCell(True, tcFontBold, 1, 4)
               .EndTable
               
            ElseIf mArray(i, col.C_DATA_GROUP) <> "01" And mArray(i, col.C_DATA_GROUP) <> "02" Then
               If mArray(i + 1, col.C_DATA_GROUP) <> "03" Then
                  .PenWidth = 30
                     Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 5, 6)
                  .PenWidth = 0
               End If
               
               .StartTable
                  strDetail = "|||" & mArray(i, col.C_ACC_NAME) & "|" & mArray(i, col.C_DR_AMT) & "|" & _
                                      mArray(i, col.C_CR_AMT) & "|"
                  Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
                  Call .TableCell(True, tcFontBold, 1, 4, 1, 6)

                  .PenWidth = 30
                     Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 5, 6)
                  .PenWidth = 0
                  
               .EndTable
               
            Else
               If strTmpMonth <> mArray(i, col.C_JOURNAL_MONTH) Then
                  strDetail = mArray(i, col.C_JOURNAL_MONTH) & "|" & mArray(i, col.C_JOURNAL_DAY) & "|" & _
                                    mArray(i, col.C_JOURNAL_NO) & "|" & mArray(i, col.C_ACC_NAME) & "|" & _
                                    mArray(i, col.C_DR_AMT) & "|" & mArray(i, col.C_CR_AMT) & "|" & _
                                    mArray(i, col.C_BALANCE_AMT)
               Else
                  strDetail = "|" & mArray(i, col.C_JOURNAL_DAY) & "|" & _
                                    mArray(i, col.C_JOURNAL_NO) & "|" & mArray(i, col.C_ACC_NAME) & "|" & _
                                    mArray(i, col.C_DR_AMT) & "|" & mArray(i, col.C_CR_AMT) & "|" & _
                                    mArray(i, col.C_BALANCE_AMT)
               End If
               
               strTmpMonth = mArray(i, col.C_JOURNAL_MONTH)
            
               Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "1|1|1|0.95|1|1|1")
            End If
            
            oldSeqNo = mArray(i, col.C_SEQ_NO)
                        
        Next i
         
         dblTextHieght = 0
         strDetail = "|||||||"
         Call CalTable(mvsp, pcol, DETAIL_FORMAT, strDetail, dblTextHieght)
         Do While (.currentY + (dblTextHieght * 2)) < (.PageHeight - .MarginBottom - (dblTextHieght * 4))
               Call .AddTable(DETAIL_FORMAT, "", strDetail, pcol)
         Loop
      
         .FreeLine
         .FontBold = G_FONTBOLDTOP
         .TableBorder = tbNone
         
         DETAIL_FORMAT = "^10|>10|^29|>12|^29|^10;"
         strDetail = "|ผู้จัดทำ||ผู้ตรวจสอบ||"
         Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")
         Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 3)
         Call DrawUnderline(mvsp, "S", DETAIL_FORMAT, 5)

      
      .EndDoc
      
      End With

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function


