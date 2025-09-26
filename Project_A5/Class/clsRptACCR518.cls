VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR518"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const TITLE_NAME As String = "รายงานงบทดลอง (รายหน่วยงาน)"
Private Const C_ORIENTATION = orLandscape

Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2 As String
Private DETAIL_FORMAT  As String
Private DETAIL_FORMAT_AMT  As String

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
Private isLastPage As Boolean

Private Enum COL
   C_ACC_CODE
   C_ORG_FULLCODE
   C_ORG_NAME
   C_ACC_NAME
   C_DR_MM_AMT
   C_CR_MM_AMT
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

   mvsp.CancelPrintFile = mvsp.SaveFile And Not isLastPage
   Call PrintFooterGlobal(mvsp, SCREEN_ID)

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
   Dim sHeader1 As String
   Dim sHeader2 As String
   Dim sHeader3 As String
   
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

      sHeader1 = "กระดาษทำการงบทดลอง ประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
      sHeader2 = "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง"
      sHeader3 = mParam("ORG_CODE") & " " & mParam("ORG_NAME")
      Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<25|^50|>25;", fmtHeader2:="<25|^50|>25;", fmtHeader3:="<25|^50|>25;")

      
'      HEAD_FORMAT = "<25|^50|>25;"
'      strprint = "|กระดาษทำการงบทดลอง ประจำปีงบประมาณ " & mParam("BUDGET_YEAR") & "|"
'      Call .AddTable(HEAD_FORMAT, "", strprint, pcol())
'
'      .StartTable

'         strprint = "|เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง"
'
'         strprint = strprint & "|วันที่พิมพ์: " & GetServerUserDate(True)
'
'         Call .AddTable(HEAD_FORMAT, "", strprint, pcol())
'         Call .TableCell(False, tcFontBold, 1, 3)
'         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
'      .EndTable
      
'      strprint = "|" & mParam("ORG_CODE") & " " & mParam("ORG_NAME") & "|"
'      Call .AddTable(HEAD_FORMAT, "", strprint, pcol())

      .FontSize = G_FONTSIZETOP
      .FontBold = False
      Call .FreeLine

      Call PrintHeader

      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
      .CancelPrintFile = False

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
Dim dblTmpY As Double

   If Not mblnPrintHeader Then Exit Sub


   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns

   dblTmpY = mvsp.currentY
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 4)
   strprint = "รหัสบัญชีย่อย|รายการ|ณ วันที่ 30 กันยายน " & mParam("BUDGET_YEAR") & "|"
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT, strprint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 3, 3)
   strprint = "||Dr.|Cr."
   Call mvsp.AddTable_MAdj(COLUMN_FORMAT2, strprint, pcol, "")
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 4)
   
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 1, dblTmpY, mvsp.currentY)
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 4, dblTmpY, mvsp.currentY)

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
Dim Rowcount As Long
Dim pdata(0 To COL.C_COUNT) As String
Dim i As Long
Dim strprint As String
Dim pcol() As Long
Dim cls As clsPipeData

   GetData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_RepACCR518", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(gSaSc.SASDGetValue(rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL.C_ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.C_DR_MM_AMT, "DR_YY_AMT")
   Call cls.SetValue(COL.C_CR_MM_AMT, "CR_YY_AMT")

   Call mArray.Init(COL.C_COUNT)
   For i = 0 To Rowcount - 1
      pdata(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
      pdata(COL.C_ORG_FULLCODE) = Format_Org(cls.GetValue(COL.C_ORG_FULLCODE))
      pdata(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pdata(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
      pdata(COL.C_DR_MM_AMT) = Format_Money(cls.GetValue(COL.C_DR_MM_AMT))
      pdata(COL.C_CR_MM_AMT) = Format_Money(cls.GetValue(COL.C_CR_MM_AMT))

      mArray.Add pdata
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
Dim strDetail As String
Dim dblDrAmt As Double
Dim dblCrAmt As Double
Dim i As Long

   Operate = False
      With mvsp
          HEAD_FORMAT = "<5|<5|^50|<10|^30;"
          DETAIL_FORMAT = "^10|<60|>15|>15;"
          DETAIL_FORMAT_AMT = "^0|>70|>15|>15;"
          COLUMN_FORMAT = "^10|^60|^30|^0;"
          COLUMN_FORMAT2 = "^10|^60|^15|^!15;"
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

         dblDrAmt = 0
         dblCrAmt = 0

         For i = 1 To mArray.ItemCount
            
            strDetail = mArray(i, COL.C_ACC_CODE) & "|" & mArray(i, COL.C_ACC_NAME) & "|" & _
                               mArray(i, COL.C_DR_MM_AMT) & "|" & mArray(i, COL.C_CR_MM_AMT)

            Call .AddTable_MAdj(DETAIL_FORMAT, strDetail, pcol, "")

            dblDrAmt = dblDrAmt + CDbl(Unformat_Money(mArray(i, COL.C_DR_MM_AMT)))
            dblCrAmt = dblCrAmt + CDbl(Unformat_Money(mArray(i, COL.C_CR_MM_AMT)))
            
         Next i
         
         .FontBold = True
         strDetail = "|รวม|" & Format_Money(str(dblDrAmt)) & "|" & Format_Money(str(dblCrAmt))
         Call .AddTable_MAdj(DETAIL_FORMAT_AMT, strDetail, pcol, "")
         .currentY = .currentY + 100
         Call DrawUnderline(mvsp, "D", DETAIL_FORMAT_AMT, 3, 4)
         .currentY = .currentY - 100

         isLastPage = True
         
      .EndDoc

        Call PrintOverlayPageNo(mvsp)
      
      End With

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function
