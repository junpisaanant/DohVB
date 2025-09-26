VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR207"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME = "รายงานทะเบียนสรุปการขายทอดตลาดเครื่องจักร"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String
Private DETAIL_FORMAT_AMT As String

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private mblnPrintDetailDone As Boolean
Private SCREEN_ID As String
Private MODULE_NAME As String
Private oldRcoNo As String

Dim strPrint As String
Dim pCol() As Long
Dim OldEQTypeCode As String
Dim OldRentCode As String

Dim isLastPage As Boolean

Private Enum COL
   C_TYPE_ORDER
   C_ORG_NAME
   C_ORG_CODE
   C_FUND_CODE
   C_RCP_NO
   C_RCP_DATE
   C_RCP_AMT
   C_CNT
   C_DOH_NO
   C_P126_DOC_NO
   C_RECEIVE_DATE
   C_SEND_TREASURY_AMT
   C_GF15_NO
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
   Dim pCol() As Long
   
   mvsp.CancelPrintFile = Not isLastPage
   If Not mblnPrintDetailDone Then Call DrawLineHorizonSpecial(mvsp, pCol, DETAIL_FORMAT, 1, 13)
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
   Dim pCol() As Long
   Dim strFormat As String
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

      HEAD_FORMAT = "<22|^54|>24;"
      
      Call .AddTable(HEAD_FORMAT, "", "|เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|", pCol())
      
      .StartTable
         
         strPrint = "|รายงานสรุปทะเบียนรายได้ขายทอดตลาดเครื่องจักร"
         
         strPrint = strPrint & "|วันที่พิมพ์: " & GetServerUserDate(True)
         
         Call .AddTable(HEAD_FORMAT, "", strPrint, pCol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
   
      strPrint = "|ประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
      strPrint = strPrint & "|"
      Call .AddTable(HEAD_FORMAT, "", strPrint, pCol())

'      Call .FreeLine
      
      strPrint = "|ตามประกาศขายทอดตลาดตั้งแต่วันที่ "
      If mParam("DATE_FROM") <> gConstMskDate Then
         strPrint = strPrint & ThaiLongDate(DateDMY2YMD(mParam("DATE_FROM"))) & " ถึง " & ThaiLongDate(DateDMY2YMD(mParam("DATE_TO")))
      Else
         strPrint = strPrint & "1 ตุลาคม " & Val(mParam("BUDGET_YEAR")) - 1 & " ถึง 30 กันยายน " & mParam("BUDGET_YEAR")
      End If
      
      strPrint = strPrint & "|"
      
      Call .AddTable(HEAD_FORMAT, "", strPrint, pCol())

      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      strPrint = "เงื่อนไข: แสดงข้อมูลตาม " & mParam("DATE_TYPE_NAME")
      
      If mParam("JR_RCP_BG_YEAR") <> "" Then
            strPrint = strPrint & ", ปีงบฯ ที่เงินเข้ากระทรวงการคลัง " & mParam("JR_RCP_BG_YEAR")
      End If
      
      If mParam("ORG_CODE_FROM") <> gConstOrgFormat Then
         If mParam("ORG_CODE_FROM") <> mParam("ORG_CODE_TO") Then
            strPrint = strPrint & " , หน่วยงาน " & mParam("ORG_CODE_FROM") & " ถึง " & mParam("ORG_CODE_TO")
         Else
            strPrint = strPrint & " , หน่วยงาน " & mParam("ORG_CODE_FROM") & "  " & mParam("ORG_NAME_FROM")
         End If
      End If
                  
      strPrint = strPrint & "|"
      
      Call .AddTable("100|;", "", strPrint, pCol())
      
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


Dim pCol() As Long
Dim tbdTemp As TableBorderSettings

Dim sTableHead As String

Dim i As Long
Dim dblTmpCurY As Double
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER - 1
   mvsp.FontBold = False
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   
   Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT, 1, 13)
   dblTmpCurY = mvsp.currentY
   strPrint = "|หน่วยงาน|รหัส|รหัสต้นทุน|เลขที่ พ.1-26|เลขที่ / เล่มที่|วันที่ออก|จำนวนเงิน|จำนวน|หมายเลข|วันที่เงินเข้าใน|จำนวนเงินเข้า|เลขที่"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
   strPrint = "|||||ใบเสร็จรับเงิน|ใบเสร็จรับเงิน||(เครื่อง/คัน)|เครื่องจักร|ระบบ GFMIS|ในระบบ GFMIS|GF15"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
   Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT, 1, 13)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT, 1, dblTmpCurY, mvsp.currentY)
   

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
Dim pCol() As Long
Dim cls As clsPipeData
Dim newP126DocNo As String
Dim oldP126DocNo As String
Dim newRcpNo As String
Dim oldRcpNo As String
Dim cnt As String
Dim dohNo As String

   GetData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JR_RCP_BG_YEAR", mParam("JR_RCP_BG_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATE_TYPE", mParam("DATE_TYPE")) Then GoTo BEFORE_EXIT
   
   If mParam("DATE_FROM") <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DATE_FROM", DateDMY2YMD(mParam("DATE_FROM"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "DATE_TO", DateDMY2YMD(mParam("DATE_TO"))) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("ORG_CODE_FROM") <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", Unformat_Org(mParam("ORG_CODE_FROM"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(mParam("ORG_CODE_TO"))) Then GoTo BEFORE_EXIT
   End If


   If Not CallService(gSaSc, "A2_RepACCR207", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = Val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.C_TYPE_ORDER, "TYPE_ORDER")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.C_FUND_CODE, "FUND_CODE")
   Call cls.SetValue(COL.C_RCP_NO, "RCP_NO")
   Call cls.SetValue(COL.C_RCP_DATE, "RCP_DATE")
   Call cls.SetValue(COL.C_RCP_AMT, "RCP_AMT")
   Call cls.SetValue(COL.C_CNT, "CNT")
   Call cls.SetValue(COL.C_DOH_NO, "DOH_NO")
   Call cls.SetValue(COL.C_P126_DOC_NO, "P126_DOC_NO")
   Call cls.SetValue(COL.C_RECEIVE_DATE, "RECEIVE_DATE")
   Call cls.SetValue(COL.C_SEND_TREASURY_AMT, "SEND_TREASURY_AMT")
   Call cls.SetValue(COL.C_GF15_NO, "GF15_NO")

   Call mArray.Init(COL.C_COUNT)
   
   newP126DocNo = ""
   oldP126DocNo = ""
   newRcpNo = ""
   oldRcpNo = ""
   
   For i = 0 To RowCount - 1
    
   
      pData(COL.C_TYPE_ORDER) = cls.GetValue(COL.C_TYPE_ORDER)

      newP126DocNo = cls.GetValue(COL.C_P126_DOC_NO)
'      If newP126DocNo <> oldP126DocNo Then
         pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
         pData(COL.C_ORG_CODE) = cls.GetValue(COL.C_ORG_CODE)
         pData(COL.C_FUND_CODE) = cls.GetValue(COL.C_FUND_CODE)
         pData(COL.C_P126_DOC_NO) = newP126DocNo
'      Else
'         pData(COL.C_ORG_NAME) = ""
'         pData(COL.C_ORG_CODE) = ""
'         pData(COL.C_FUND_CODE) = ""
'         pData(COL.C_P126_DOC_NO) = ""
'      End If
      
      newRcpNo = cls.GetValue(COL.C_RCP_NO)
'      If newRcpNo <> oldRcpNo Then
        pData(COL.C_RCP_NO) = newRcpNo
        pData(COL.C_RCP_DATE) = ThaiDate(cls.GetValue(COL.C_RCP_DATE))
        pData(COL.C_RCP_AMT) = Format_Money(cls.GetValue(COL.C_RCP_AMT))
        pData(COL.C_RECEIVE_DATE) = ThaiDate(cls.GetValue(COL.C_RECEIVE_DATE))
        pData(COL.C_SEND_TREASURY_AMT) = Format_Money(cls.GetValue(COL.C_SEND_TREASURY_AMT))
        pData(COL.C_GF15_NO) = cls.GetValue(COL.C_GF15_NO)
'      Else
'        pData(COL.C_RCP_NO) = ""
'        pData(COL.C_RCP_DATE) = ""
'        pData(COL.C_RCP_AMT) = ""
'        pData(COL.C_RECEIVE_DATE) = ""
'        pData(COL.C_SEND_TREASURY_AMT) = ""
'        pData(COL.C_GF15_NO) = ""
'      End If
      
      cnt = cls.GetValue(COL.C_CNT)
      If cnt <> "0" Then
            pData(COL.C_CNT) = cnt
      Else
            pData(COL.C_CNT) = ""
      End If
      
      dohNo = cls.GetValue(COL.C_DOH_NO)
      If dohNo <> "" Then
         pData(COL.C_DOH_NO) = Format_Machine(dohNo)
      Else
         pData(COL.C_DOH_NO) = ""
      End If
      
      mArray.Add pData
      
      oldRcpNo = newRcpNo
      oldP126DocNo = newP126DocNo
      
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
Dim strDetail As String
Dim dblAmt As String
Dim dblGFMISAmt As String
Dim dblTextHieght As Double
Dim dblTmpLine As Double
Dim dblTmpLine2 As Double
Dim eqCount As Long
Dim totEqCount As Long
Dim oP126No As String

   Operate = False
      With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = "^!0|<15|^4|^7|<12|^10|^7|>8|^6|^8|^8|>8|<!7;"
      COLUMN_FORMAT = "^!0|^15|^4|^7|^12|^10|^7|^8|^6|^8|^8|^8|^!7;"
      DETAIL_FORMAT_AMT = "^!0|^0|^0|^0|^0|^0|>55|>8|^6|^0|>16|>8|<!7;"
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
      .FontSize = G_FONTSIZEDETAIL - 1
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbColumns
      
      If Not mArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If
      
      dblAmt = 0
      dblGFMISAmt = 0
      eqCount = 0
      oldRcoNo = ""
      oP126No = ""
      mblnPrintDetailDone = False

      For i = 1 To mArray.ItemCount
            If mArray(i, COL.C_TYPE_ORDER) = "1" Then
                .TableBorder = tbColumns
                
                  If oP126No = mArray(i, COL.C_P126_DOC_NO) Then
                        If oldRcoNo = mArray(i, COL.C_RCP_NO) Then
                            Call DrawLineHorizonSpecial(mvsp, pCol, DETAIL_FORMAT, 9, 13)
                            strDetail = "||||||||" & mArray(i, COL.C_CNT) & "|" & mArray(i, COL.C_DOH_NO) & "|||"
'                            "|หน่วยงาน|รหัส|รหัสต้นทุน|เลขที่ พ.1-26|เลขที่ / เล่มที่|วันที่ออก|จำนวนเงิน|จำนวน|หมายเลข|วันที่เงินเข้าใน|จำนวนเงินเข้า|เลขที่"
                        Else
                            Call DrawLineHorizonSpecial(mvsp, pCol, DETAIL_FORMAT, 6, 13)
                            strDetail = "|||||" & mArray(i, COL.C_RCP_NO) & "|" & mArray(i, COL.C_RCP_DATE) & "|" & mArray(i, COL.C_RCP_AMT) & "|" & mArray(i, COL.C_CNT) & "|" & _
                                                mArray(i, COL.C_DOH_NO) & "|" & mArray(i, COL.C_RECEIVE_DATE) & "|" & _
                                                mArray(i, COL.C_SEND_TREASURY_AMT) & "|" & mArray(i, COL.C_GF15_NO)
                        End If

                  Else
                          Call DrawLineHorizonSpecial(mvsp, pCol, DETAIL_FORMAT, 1, 13)
                           strDetail = "|" & mArray(i, COL.C_ORG_NAME) & "|" & mArray(i, COL.C_ORG_CODE) & "|" & mArray(i, COL.C_FUND_CODE) & "|" & _
                                                mArray(i, COL.C_P126_DOC_NO) & "|" & mArray(i, COL.C_RCP_NO) & "|" & mArray(i, COL.C_RCP_DATE) & "|" & mArray(i, COL.C_RCP_AMT) & "|" & mArray(i, COL.C_CNT) & "|" & _
                                                mArray(i, COL.C_DOH_NO) & "|" & mArray(i, COL.C_RECEIVE_DATE) & "|" & _
                                                mArray(i, COL.C_SEND_TREASURY_AMT) & "|" & mArray(i, COL.C_GF15_NO)
                  End If
                  
                  dblTextHieght = 0
                  Call CalTable(mvsp, pCol, DETAIL_FORMAT, strDetail, dblTextHieght)
                  If mArray(i + 1, COL.C_TYPE_ORDER) <> "1" And (.currentY + (dblTextHieght * 3)) > (.PageHeight - .MarginBottom) Then
                     .NewPage
                  End If
                  
                  If i + 1 = mArray.ItemCount And (.currentY + (dblTextHieght * 4)) > (.PageHeight - .MarginBottom) Then
                     .NewPage
                  End If
   
                  Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pCol, "0|0|0|0|0.98|0|0|0|0|0|0|0|0")
                  dblTmpLine = .currentY
                  eqCount = eqCount + Val(Unformat_Money(mArray(i, COL.C_CNT)))
                 
            Else
             
                .TableBorder = tbAll
                strDetail = "||||||จำนวนเงินรวม|" & mArray(i, COL.C_RCP_AMT) & "|" & mArray(i, COL.C_CNT) & "||จำนวนเงินเข้าในระบบ GFMIS|" & mArray(i, COL.C_SEND_TREASURY_AMT) & "|"
'               strDetail = "|||||จำนวนเงินรวม|" & mArray(i, COL.C_RCP_AMT) & "|" & mArray(i, COL.C_CNT) & "|จำนวนเงินเข้าในระบบ GFMIS||" & mArray(i, COL.C_SEND_TREASURY_AMT) & "|"
               eqCount = 0
               dblAmt = dblAmt + CDbl(Unformat_Money(mArray(i, COL.C_RCP_AMT)))
               totEqCount = totEqCount + Val(Unformat_Money(mArray(i, COL.C_CNT)))
                
               dblGFMISAmt = dblGFMISAmt + CDbl(Unformat_Money(mArray(i, COL.C_SEND_TREASURY_AMT)))
               Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
               
               .StartTable
                  Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pCol, "")
                  Call .TableCell(True, tcFontBold, 1, 1, 1, 13)
                  Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 13)
               .EndTable
               dblTmpLine2 = .currentY
                  .currentY = dblTmpLine
                  Call DrawLineHorizonSpecial(mvsp, pCol, DETAIL_FORMAT, 1, 13)
                  .currentY = dblTmpLine2
               End If
            
               oP126No = mArray(i, COL.C_P126_DOC_NO)
               oldRcoNo = mArray(i, COL.C_RCP_NO)
            
            Next i
            
            mblnPrintDetailDone = True
            
            dblTmpLine = .currentY
            strDetail = "||||||รวมทั้งสิ้น|" & Format_Money(str(dblAmt)) & "|" & Format_Number(str(totEqCount), 0) & "||รวมเงินเข้าในระบบ GFMIS ทั้งสื้น|" & Format_Money(str(dblGFMISAmt)) & "|"
'            strDetail = "||||||รวมทั้งสิ้น|" & Format_Money(str(dblAmt)) & "|" & Format_Number(str(totEqCount), 0) & "||รวมจำนวนเงินเข้าในระบบ GFMIS ทั้งสื้น|" & Format_Money(str(dblGFMISAmt)) & "|"
            
            Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
            .StartTable
                        
            Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pCol, "")
            Call .TableCell(True, tcFontBold, 1, 1, 1, 13)
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 13)
         .EndTable
         
         dblTmpLine2 = .currentY
         .currentY = dblTmpLine
         Call DrawLineHorizonSpecial(mvsp, pCol, DETAIL_FORMAT, 1, 13)
         .currentY = dblTmpLine2

        Call DrawLineHorizonSpecial(mvsp, pCol, DETAIL_FORMAT, 1, 13)
        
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



