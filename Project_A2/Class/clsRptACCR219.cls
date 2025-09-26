VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR219"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME = "รายงานทะเบียนคุมเจ้าหนี้เงินประกันสัญญา / เงินหลักประกันสู้ราคาขายทอดตลาด"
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
   C_RCP_DATE
   C_RCP_NO
   C_BAIL_TYPE
   C_RCP_DESC
   C_RCP_AMT
   C_RETURN_AMT
   C_GRIPE_AMT
   C_DOH_NO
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

Private Function clsReport_ExcelPrint(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errCode As Long) As Boolean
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

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   If Not Operate(errCode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   mvsp.CancelPrintFile = Not isLastPage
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
   
   Dim DelimitterChar As String
   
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

      HEAD_FORMAT = "<20|^56|>24;"
      
      Call .AddTable(HEAD_FORMAT, "", "|เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|", pCol())
      
      HEAD_FORMAT = "<20|^60|>20;"
      strPrint = "|" & TITLE_NAME & "|"
      Call .AddTable(HEAD_FORMAT, "", strPrint, pCol())
           
      HEAD_FORMAT = "<20|^56|>24;"
      .StartTable
         
         strPrint = "|ประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
         strPrint = strPrint & "|วันที่พิมพ์: " & GetServerUserDate(True)
         
         Call .AddTable(HEAD_FORMAT, "", strPrint, pCol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE - 1, tcFontSize, 1, 3)
      .EndTable
      
      If mParam("DATE_FR") <> gConstMskDate Then
         If mParam("DATE_TO") <> gConstMskDate And mParam("DATE_TO") <> mParam("DATE_FR") Then
            strPrint = "|ตั้งแต่วันที่ " & ThaiLongDate(DateDMY2YMD(mParam("DATE_FR"))) & " ถึงวันที่ " & ThaiLongDate(DateDMY2YMD(mParam("DATE_TO")))
         Else
            strPrint = "|ประจำวันที่ " & ThaiLongDate(DateDMY2YMD(mParam("DATE_FR")))
         End If
      Else
         strPrint = "|ตั้งแต่วันที่ " & "1 ตุลาคม " & Val(mParam("BUDGET_YEAR")) - 1 & " ถึงวันที่ 30 กันยายน " & mParam("BUDGET_YEAR")
      End If
      
      strPrint = strPrint & "|"
      
      Call .AddTable(HEAD_FORMAT, "", strPrint, pCol())

      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      strPrint = "เงื่อนไข:"
      
      DelimitterChar = ""
      
      If mParam("ORG_CODE_FR") <> gConstOrgFormat Then
         If mParam("ORG_CODE_FR") <> mParam("ORG_CODE_TO") Then
            strPrint = strPrint & DelimitterChar & " หน่วยงาน " & mParam("ORG_CODE_FR") & " ถึง " & mParam("ORG_CODE_TO")
         Else
            strPrint = strPrint & DelimitterChar & " หน่วยงาน " & mParam("ORG_CODE_FR") & "  " & mParam("ORG_NAME_FR")
         End If
         
         DelimitterChar = ","
      End If
            
      If mParam("DATE_FR") <> gConstMskDate Then
         strPrint = strPrint & DelimitterChar & " วันที่ " & ThaiDate(DateDMY2YMD(mParam("DATE_FR")))
         DelimitterChar = ","
         If mParam("DATE_TO") <> gConstMskDate And mParam("DATE_TO") <> mParam("DATE_FR") Then
              strPrint = strPrint & " ถึง " & ThaiDate(DateDMY2YMD(mParam("DATE_TO")))
         End If
      End If
      
      If mParam("BAIL_TYPE_NAME") <> "" Then
         strPrint = strPrint & DelimitterChar & " ประเภท " & mParam("BAIL_TYPE_NAME")
         DelimitterChar = ","
      End If
      
      If mParam("CREDITOR_NAME") <> "" Then
         strPrint = strPrint & DelimitterChar & " ชื่อเจ้าหนี้ " & mParam("CREDITOR_NAME")
         DelimitterChar = ","
      End If
      
      If mParam("STATUS_NAME") <> "" Then
         strPrint = strPrint & DelimitterChar & " สถานะ " & mParam("STATUS_NAME")
         DelimitterChar = ","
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
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = False
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   
   Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT, 1, 9)
   dblTmpCurY = mvsp.currentY
   strPrint = "|หน่วยงาน|วันที่รับเงิน|เลขที่ใบเสร็จรับเงิน|ประเภท|รายละเอียด|จำนวนเงิน|จำนวนเงิน|จำนวนเงิน"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
   strPrint = "||||||ที่รับจากเจ้าหนี้|ที่คืนให้เจ้าหนี้|ที่ยึดจากเจ้าหนี้"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
   Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT, 1, 9)
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT, 1, dblTmpCurY, mvsp.currentY)
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errCode As Long) As Boolean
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

   GetData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   
   If mParam("DATE_FR") <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DATE_FR", DateDMY2YMD(mParam("DATE_FR"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "DATE_TO", DateDMY2YMD(mParam("DATE_TO"))) Then GoTo BEFORE_EXIT
   End If
   
   If mParam("ORG_CODE_FR") <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", Unformat_Org(mParam("ORG_CODE_FR"))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(mParam("ORG_CODE_TO"))) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_TYPE", mParam("BAIL_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREDITOR_ID", mParam("CREDITOR_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", mParam("STATUS")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_RepACCR219", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = Val(gSaSc.SASDGetValue(rcode, "RECORD_COUNT"))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, columnpipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.C_TYPE_ORDER, "TYPE_ORDER")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_RCP_DATE, "RCP_DATE")
   Call cls.SetValue(COL.C_RCP_NO, "RCP_NO")
   Call cls.SetValue(COL.C_BAIL_TYPE, "BAIL_TYPE")
   Call cls.SetValue(COL.C_RCP_DESC, "RCP_DESC")
   Call cls.SetValue(COL.C_RCP_AMT, "RCP_AMT")
   Call cls.SetValue(COL.C_RETURN_AMT, "RETURN_AMT")
   Call cls.SetValue(COL.C_GRIPE_AMT, "GRIPE_AMT")
   Call cls.SetValue(COL.C_DOH_NO, "DOH_NO")

   Call mArray.Init(COL.C_COUNT)
   For i = 0 To RowCount - 1
      pData(COL.C_TYPE_ORDER) = cls.GetValue(COL.C_TYPE_ORDER)
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pData(COL.C_RCP_DATE) = ThaiDate(cls.GetValue(COL.C_RCP_DATE))
      pData(COL.C_RCP_NO) = cls.GetValue(COL.C_RCP_NO)
      pData(COL.C_BAIL_TYPE) = cls.GetValue(COL.C_BAIL_TYPE)
      pData(COL.C_RCP_DESC) = cls.GetValue(COL.C_RCP_DESC)
      pData(COL.C_RCP_AMT) = Format_Money(cls.GetValue(COL.C_RCP_AMT))
      pData(COL.C_RETURN_AMT) = Format_Money(cls.GetValue(COL.C_RETURN_AMT))
      pData(COL.C_GRIPE_AMT) = Format_Money(cls.GetValue(COL.C_GRIPE_AMT))
      pData(COL.C_DOH_NO) = cls.GetValue(COL.C_DOH_NO)
      mArray.Add pData
   Next i


   GetData = True

BEFORE_EXIT:
    Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
    Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(errCode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim strDetail As String
   Dim dblAmt As String
   Dim dblRetAmt As String
   Dim dblGripeAmt As String
   Dim oldOrgName As String
   Dim sDohNo As String

   Dim dblTextHieght As Double

   Operate = False
   With mvsp
      HEAD_FORMAT = "^50|^10|^20|^20;"
      DETAIL_FORMAT = "^!0|<14|^7|<10|<20|<25|>8|>8|>!8|;"
      COLUMN_FORMAT = "^!0|^14|^7|^10|^20|^25|^8|^8|^!8|;"
      DETAIL_FORMAT_AMT = "^!0|^0|^0|^0|^0|>76|>8|>8|>!8|;"
      SCREEN_ID = mParam("SCREEN_ID")
      MODULE_NAME = "clsRpt" & SCREEN_ID
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      '      If Not GetData(errcode) Then Exit Function
      Call GetData(errCode)
      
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
      
      dblAmt = 0
      dblRetAmt = 0
      dblGripeAmt = 0
      oldRcoNo = ""
      For i = 1 To mArray.ItemCount
            sDohNo = mArray(i, COL.C_DOH_NO)
         If mArray(i, COL.C_TYPE_ORDER) = "1" Then
            If sDohNo <> "" Then
                strDetail = "|" & mArray(i, COL.C_ORG_NAME) & "|" & mArray(i, COL.C_RCP_DATE) & "|" & _
                        mArray(i, COL.C_RCP_NO) & "|" & mArray(i, COL.C_BAIL_TYPE) & vbCrLf & " (" & Format_Machine(sDohNo) & ")" & _
                        "|" & mArray(i, COL.C_RCP_DESC) & "|" & mArray(i, COL.C_RCP_AMT) & "|" & mArray(i, _
                        COL.C_RETURN_AMT) & "|" & mArray(i, COL.C_GRIPE_AMT)
            Else
                strDetail = "|" & mArray(i, COL.C_ORG_NAME) & "|" & mArray(i, COL.C_RCP_DATE) & "|" & _
                        mArray(i, COL.C_RCP_NO) & "|" & mArray(i, COL.C_BAIL_TYPE) & "|" & mArray(i, _
                        COL.C_RCP_DESC) & "|" & mArray(i, COL.C_RCP_AMT) & "|" & mArray(i, _
                        COL.C_RETURN_AMT) & "|" & mArray(i, COL.C_GRIPE_AMT)
             End If
                  
            dblTextHieght = 0
            Call CalTable(mvsp, pCol, DETAIL_FORMAT, strDetail, dblTextHieght)
                    
            If mArray(i + 1, COL.C_TYPE_ORDER) <> "1" And (.currentY + (dblTextHieght * 3)) > ( _
                    .PageHeight - .MarginBottom) Then
               .NewPage
            End If
                  
            If i + 1 = mArray.ItemCount And (.currentY + (dblTextHieght * 4)) > (.PageHeight - _
                    .MarginBottom) Then
               .NewPage
            End If
   
            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pCol, "0|0|0|0.95|0.95|0.95|0|0|0")
                  
            oldOrgName = mArray(i, COL.C_ORG_NAME)
         Else
               
            strDetail = "|||||รวม " & oldOrgName & "|" & mArray(i, COL.C_RCP_AMT) & "|" & mArray(i, _
                    COL.C_RETURN_AMT) & "|" & mArray(i, COL.C_GRIPE_AMT) & "|"
                  
            dblAmt = dblAmt + CDbl(Unformat_Money(mArray(i, COL.C_RCP_AMT)))
            dblRetAmt = dblRetAmt + CDbl(Unformat_Money(mArray(i, COL.C_RETURN_AMT)))
            dblGripeAmt = dblGripeAmt + CDbl(Unformat_Money(mArray(i, COL.C_GRIPE_AMT)))
                      
            Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
            .StartTable
            Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pCol, "")
            Call .TableCell(True, tcFontBold, 1, 1, 1, 9)
            Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 9)
            .EndTable
         End If
            
         oldRcoNo = mArray(i, COL.C_RCP_NO)
         
      Next i
            
      strDetail = "|||||รวมทั้งสิ้น|" & Format_Money(str(dblAmt)) & "|" & Format_Money(str( _
              dblRetAmt)) & "|" & Format_Money(str(dblGripeAmt)) & "|"
      Call CheckNewPage(mvsp, "<100|;", strDetail, -1 * (.MarginTop))
      .StartTable
                        
      Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pCol, "")
      Call .TableCell(True, tcFontBold, 1, 1, 1, 9)
      Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 9)
      .EndTable
        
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

