VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS295"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSF295"
Private Const SCREEN_ID = "EMSF295"
Private Const TITLE_NAME = "การประมาณการรายได้ค่าเช่าประจำปี"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String  '= "<30|^40|>30;"
Private C_HEAD_FILE_FORMAT2 As String  '= "<70|>30;"
Private C_HEAD_FILE_FORMAT3 As String  '= "<8|<22|^40|>30;"   'for rectangle
Private COLUMN_FORMAT   As String '= "^8|^15|^20|^22|^35;"
Private DETAIL_FORMAT   As String '= "^8|^15|<20|>22|<35;"


Private Enum COL
   SEQ = 0
   DOH_NO
   RENT_GROUP_CODE_DESC
   RENT_GROUP_NAME
   EQ_STATUS_NAME
   RENT_AMT_YEAR1
   RENT_AMT_YEAR2
   RENT_DESC
   TOTAL_RENT
   EST_RENT_AMT
   EST_UTILIZATION
   
   DOH_ID
   RENT_EST_D_ID
   MIN_HOUR
   RATE_BOOK_TYPE
   RATE_DOC_NO
   MONTH_RATE_STEP
   STEP_NO
   RENT_GROUP_CODE
   RENT_TYPE_NAME
   RENT_TYPE_CODE
   RENT_RATE
   Remark
   EQ_TYPE_CODE
   STD_TIME
   RENT_MONTHS
   RENT_WEEKS
   RENT_DAYS
   RENT_HOURS
   count
End Enum

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private mReporterName As String
Private mReporerPos As String
Private mReporterDate As String
Private mBudgetyear As String
Private mMonth As String

Private sumAmt(0 To 2) As Double
Dim flaglastrec As Boolean
Dim strPrint As String
Dim pCol() As Long
Dim mYY As Double
Dim mFlag_Chk_Use As Boolean
Private mOverleyY As Double
Private mOrgName As String
Private mOrgCode As String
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

Public Property Let Org_Name(val As String)
   mOrgName = val
End Property
Public Property Let ORG_CODE(Name As String)
   mOrgCode = Name
End Property


Public Property Let Month(val As String)
   mMonth = val
End Property
Public Property Let BudgetYear(val As String)
   mBudgetyear = val
End Property
Public Property Let ReporterName(Name As String)
   mReporterName = Name
End Property
Public Property Let ReporterPos(pos As String)
   mReporerPos = pos
End Property
Public Property Let ReporterDate(data As String)
   mReporterDate = data
End Property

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

End Property
Public Property Set aData(data As CgrdArray)
   Set mArray = data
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

Public Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle

   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle

   If Not Operate(errCode) Then
      Previews = False
   Else
      Previews = True
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   Call PrintFooterGlobal(mVSP, "EMSS295")
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strBudget As String
   Dim strDate As String
   Dim strORg_name As String
   Dim pCol() As Long
   Dim strFormat As String
   With mVSP
      
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub

      
      .TableBorder = tbNone
      

      .FontSize = G_FONTSIZEHEADER
      mOverleyY = .currentY

      
      Call PrintHeaderGlobal(mVSP, TITLE_NAME & "งบประมาณ " & mBudgetyear, "", strDate, , , , , , "เงื่อนไข : ศูนย์เครื่องจักรกล " & mOrgCode & " " & mOrgName)
      
      
      
'==========================================================================================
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

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim mYY As Double
   If Not mblnPrintHeader Then Exit Sub
   
   
   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   mYY = mVSP.currentY
   Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT, 1, 5)
   sTableHead = "ลำ" & vbNewLine & "ดับที่|หมายเลข" & vbNewLine & "เครื่องจักรกล|รหัส-กลุ่ม" & vbNewLine & "เครื่องจักรกล|ชื่อกลุ่มเครื่องจักนกล|" & _
                "ค่าเช่า ปี" & val(mBudgetyear) - 2 & "|ค่าเช่า ปี" & val(mBudgetyear) - 1 & mMonth & _
                "|อัตราค่าเช่า|จำนวนต่อปี|ค่าเช่าประมาณการ" & vbNewLine & "(บาท)|UTILIZATION" & vbNewLine & "จากการประมาณการ;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())
   

   
'   Call DrawLineVerticalSpecial(mVSP, pCol, COLUMN_FORMAT, 1, mVSP.currentY, mYY)
'   Call mVSP.DrawLine(mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mYY)
'   Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT, 1, 5)
   
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub



Private Function Operate(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long


  C_HEAD_FILE_FORMAT = "<30|^40|>30;"
  C_HEAD_FILE_FORMAT2 = "<70|>30;"
  C_HEAD_FILE_FORMAT3 = "<8|<22|^40|>30;"     'for rectangle
  COLUMN_FORMAT = "^4|^8|^7|^17|^10|^10|^12|^12|^10|^10;"
  DETAIL_FORMAT = "^4|^8|^7|<17|>10|>10|<12|<12|>10|>10;"
  
' "|||||||||"

'   sTableHead = "ลำดับที่|หมายเลขเครื่องจักรกล|รหัส-กลุ่มเครื่องจักรกล|ชื่อกลุ่มเครื่องจักนกล|" & _
'                "ค่าเช่า ปี" & val(mBudgetyear) - 2 & "|ค่าเช่า ปี" & val(mBudgetyear) - 1 & mMonth & _
'                "|อัตราค่าเช่า|จำนวนต่อปี|ค่าเช่าประมาณการ(บาท)|UTILIZATION จากการประมาณการ;"

   Operate = False
      With mVSP

      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 500 'G_MARGINLEFT
      .MarginRight = 500 'G_MARGINRIGHT
      .Orientation = C_ORIENTATION
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      flaglastrec = False
 
         For i = 1 To mArray.ItemCount
            strPrint = i & "|" & mArray(i, COL.DOH_NO) & "|" & mArray(i, COL.RENT_GROUP_CODE_DESC) & "|" & _
                       mArray(i, COL.RENT_GROUP_NAME) & "|" & Format_Number(mArray(i, COL.RENT_AMT_YEAR1)) & "|" & _
                       mArray(i, COL.RENT_AMT_YEAR2) & "|" & mArray(i, COL.RENT_DESC) & "|" & mArray(i, COL.TOTAL_RENT) & "|" & _
                       mArray(i, COL.EST_RENT_AMT) & "|" & mArray(i, COL.EST_UTILIZATION) & "|" & ";"
                       
            sumAmt(0) = sumAmt(0) + CDbl(UnFormat_Number(mArray(i, COL.RENT_AMT_YEAR1)))
            sumAmt(1) = sumAmt(1) + CDbl(UnFormat_Number(mArray(i, COL.RENT_AMT_YEAR2)))
            sumAmt(2) = sumAmt(2) + CDbl(UnFormat_Number(mArray(i, COL.EST_RENT_AMT)))
            'Call .AddTable(DETAIL_FORMAT, "", strPrint, pCol)
            Call CheckNewPage(mVSP, DETAIL_FORMAT, strPrint)
            Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol, "0|0|0|0.94|0|0|0|0.9|0|0")
         Next i
         
         flaglastrec = True
         mYY = .currentY
         Call Print_FootPage
         .EndDoc
         Call modUtil.PrintOverlayPageNo(mVSP, , mOverleyY)
         End With
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub Print_FootPage()
On Error GoTo ErrHandle
Dim strAPPR As String
Dim strFormat As String
Dim y1 As Long
Dim CONST_ADJ_Y As Long
   CONST_ADJ_Y = 100
   'strFormat = ">43|>22|<35;"
   
   strFormat = ">36|>10|>10|<12|<12|>10|>10;"
   
  'DETAIL_FORMAT = "^4|^8|^7|<17|>10|>10|<12|<12|>10|>10;"
  
   With mVSP
      .TableBorder = tbAll
      strPrint = "รวมทั้งหมด " & mArray.ItemCount & " รายการ|" & Format_Number(sumAmt(0)) & "|" & Format_Number(sumAmt(1)) & "|" & "||" & Format_Number(sumAmt(2)) & "|;"
      Call .AddTable(strFormat, "", strPrint, pCol)
   
      .TableBorder = tbNone
   
      strFormat = ">45|>5|^20|<10;"
      .FreeLine
      
      strPrint = "|||;"
      Call .AddTable(strFormat, "", strPrint, pCol)
      
      strPrint = "|ลงชื่อ||ผู้รายงาน;"
      Call .AddTable(strFormat, "", strPrint, pCol)
   
      .penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, pCol(), strFormat, 3, 3)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
      
   
      strPrint = "|(| " & mReporterName & "|);"
      Call .AddTable(strFormat, "", strPrint, pCol)
   
   
      .penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, pCol(), strFormat, 3, 3)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
      
   
   
      strPrint = "|ตำแหน่ง| " & mReporerPos & "|;"
      Call .AddTable(strFormat, "", strPrint, pCol)
   
      .penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, pCol(), strFormat, 3, 3)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
      
   
      strPrint = "|ลงวันที่| " & mReporterDate & "|;"
      Call .AddTable(strFormat, "", strPrint, pCol)
   
      .penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, pCol(), strFormat, 3, 3)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
      
   
   End With
'=======================================================================

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_FootPage")
   Err.Raise gErrhandler.LastErrNo, "Print_FootPage", gErrhandler.LastErrMsg
End Sub

