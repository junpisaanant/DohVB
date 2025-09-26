VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR122_124"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR122_124"
Private Const SCREEN_ID = "ACCR122_124"
Private Const TITLE_NAME = "แบบสรุปคำขอประมาณการรายจ่ายของทุนหมุนเวียน (ตารางที่ 2, 3, 11)"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"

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
Dim stmp As String

Private mBUDGET_YEAR As String
Private mEST_INCOME As String
Private mEST_PER_EXP As String
Private mEST_OPR_EXP As String
Private mEST_INV_EXP As String
Private mEST_OTH_INV_EXP As String
Private mEST_OTH_EXP As String

Private sTOTAL_EST_EXP As String
Private sDEMAND_EXP As String

Private mLAST_PER_AMT As String
Private mLAST_OPR_AMT As String
Private mLAST_INV_AMT As String
Private mLAST_OTH_INV_AMT As String
Private mLAST_OTH_AMT As String
Private mLAST_TOTAL_AMT As String
Private mLAST_EST_INCOME As String

Private sNUM_LAST_EST As String
Private sNUM_RCP As String
Private sNUM_EST_INCOME As String

Private sTOTAL_AMOUNT(0 To 4) As String



Private sYear As String
Private sMonth(1 To 12) As String
Private sDate(1 To 12) As String

Private mRCP_AMT As String

Dim Rowcount As Long
Dim tmpi As Long
Dim tmphead As String


Private Enum COL
   C_ORDER_NO
   C_BUDGET_TYPE
   C_ACC_GROUP_NAME
   C_PLAN_AMT
   C_USED_AMT
   C_EST_AMT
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
Dim Rowcount As Long

GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.Init(COL.C_COUNT)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_MONTH", mParam("BUDGET_MONTH")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_RepACCR122_124", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT


'   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

'    'Output
   mBUDGET_YEAR = Replace(SASDGetValue(gSaSc, rcode, "BUDGET_YEAR"), "|", "")
   mEST_INCOME = Replace(SASDGetValue(gSaSc, rcode, "EST_INCOME"), "|", "")
   mEST_PER_EXP = Replace(SASDGetValue(gSaSc, rcode, "EST_PER_EXP"), "|", "")
   mEST_OPR_EXP = Replace(SASDGetValue(gSaSc, rcode, "EST_OPR_EXP"), "|", "")
   mEST_INV_EXP = Replace(SASDGetValue(gSaSc, rcode, "EST_INV_EXP"), "|", "")
   mEST_OTH_INV_EXP = Replace(SASDGetValue(gSaSc, rcode, "EST_OTH_INV_EXP"), "|", "")
   mEST_OTH_EXP = Replace(SASDGetValue(gSaSc, rcode, "EST_OTH_EXP"), "|", "")
   
   sTOTAL_EST_EXP = str$(Val(mEST_PER_EXP) + Val(mEST_OPR_EXP) + Val(mEST_INV_EXP) + Val(mEST_OTH_INV_EXP) + Val(mEST_OTH_EXP))
   If Val(mEST_INCOME) <> 0 Then
      sDEMAND_EXP = str$(Val(sTOTAL_EST_EXP) / (Val(mEST_INCOME) / 1000))
   Else
      sDEMAND_EXP = str$(Val(sTOTAL_EST_EXP) / 1000)
   End If
   
   mLAST_PER_AMT = Replace(SASDGetValue(gSaSc, rcode, "LAST_PER_AMT"), "|", "")
   mLAST_OPR_AMT = Replace(SASDGetValue(gSaSc, rcode, "LAST_OPR_AMT"), "|", "")
   mLAST_INV_AMT = Replace(SASDGetValue(gSaSc, rcode, "LAST_INV_AMT"), "|", "")
   mLAST_OTH_INV_AMT = Replace(SASDGetValue(gSaSc, rcode, "LAST_OTH_INV_AMT"), "|", "")
   mLAST_OTH_AMT = Replace(SASDGetValue(gSaSc, rcode, "LAST_OTH_AMT"), "|", "")
   mLAST_TOTAL_AMT = Replace(SASDGetValue(gSaSc, rcode, "LAST_TOTAL_AMT"), "|", "")
   mLAST_EST_INCOME = Replace(SASDGetValue(gSaSc, rcode, "LAST_EST_INCOME"), "|", "")
   
   mRCP_AMT = Replace(SASDGetValue(gSaSc, rcode, "RCP_AMT"), "|", "")
   
   Rowcount = Val(SASDGetValue(gSaSc, rcode, "DETAIL_ROW_COUNT"))
   If Rowcount <= 0 Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_ORDER_NO, "ORDER_NO")
   Call cls.SetValue(COL.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(COL.C_ACC_GROUP_NAME, "ACC_GROUP_NAME")
   Call cls.SetValue(COL.C_PLAN_AMT, "PLAN_AMT")
   Call cls.SetValue(COL.C_USED_AMT, "USED_AMT")
   Call cls.SetValue(COL.C_EST_AMT, "EST_AMT")
   
   For i = 0 To Rowcount - 1
      ReDim pData(COL.C_COUNT) As String
      ReDim pData(0 To COL.C_COUNT) As String
      pData(COL.C_ORDER_NO) = cls.GetValue(COL.C_ORDER_NO)
      pData(COL.C_BUDGET_TYPE) = cls.GetValue(COL.C_BUDGET_TYPE)
      pData(COL.C_ACC_GROUP_NAME) = cls.GetValue(COL.C_ACC_GROUP_NAME)
      pData(COL.C_PLAN_AMT) = cls.GetValue(COL.C_PLAN_AMT)
      pData(COL.C_USED_AMT) = cls.GetValue(COL.C_USED_AMT)
      pData(COL.C_EST_AMT) = cls.GetValue(COL.C_EST_AMT)
      
      
      mCArray.Add pData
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


Private Sub PrintDetail()
On Error GoTo ErrHandle
Dim pic As IPictureDisp
Dim i As Long
Dim j As Long
Dim strType As String
Dim chkType As String
Dim strprint As String
Dim strPrint1 As String
Dim pcol() As Long
Dim HEADER_FORMAT1 As String
Dim HEADER_FORMAT2 As String
Dim DETAIL_FORMAT2 As String
Dim dblLastY As Double
Dim sFontName As String
Dim sFontSize As String
Dim sFontBold As String
Dim strTmp As String

      C_HEAD_FILE_FORMAT = "^100|;"
      
      With mvsp
      .Orientation = C_ORIENTATION
      If mParam("SERVICE") = "124" Then .Orientation = orPortrait
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT - 300
      .MarginRight = G_MARGINRIGHT - 300
      
      m_PWidth = .PageWidth
      m_LWidth = m_PWidth - .MarginLeft - .MarginRight
      
      sNUM_LAST_EST = Format_Money(str$(Val(mLAST_EST_INCOME) / 1000), 0)
      sNUM_RCP = Format_Money(str$(Val(mRCP_AMT) / 1000), 0)
      sNUM_EST_INCOME = Format_Money(str$(Val(mEST_INCOME) / 1000), 0)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
         .FontSize = G_FONTSIZETOP - 4
         .FontBold = G_FONTBOLDDETAIL
         sFontName = G_FONTNAMEDETAIL
         sFontSize = 12
         sFontBold = G_FONTBOLDDETAIL
         .FontName = sFontName
         .FontSize = sFontSize
         .FontBold = sFontBold
         
        Select Case mParam("SERVICE")
            Case "ALL"
                '///////////////////////// Table 2 ////////////////////////////
                HEADER_FORMAT1 = "^!11|^!15|^!14|^!50|^!10;"
                COLUMN_FORMAT = "^!11|^!7|^!8|^!14|^!10|^!10|^!10|^!10|^!10|^!10;"
                DETAIL_FORMAT = "!0|<!11|^!7|>!8|<!14|>!10|>!10|>!10|>!10|>!10|>!10;"
                DETAIL_FORMAT2 = "!0|^!11|^!7|>!8|^!14|>!10|>!10|>!10|>!10|>!10|>!10;"
                .FontName = G_FONTNAMEHEADER
                .FontSize = G_FONTSIZEHEADER
                
                .FontBold = True
                .FontUnderline = True
                .text = "ตารางที่ 2"
                .FontUnderline = False
                Call .AddTable("<5|<95;", "", "|ประมาณการรายจ่าย  ประจำปีงบประมาณ พ.ศ. " & mParam("BUDGET_YEAR") & " จำแนกตามผลผลิต/โครงการ กิจกรรมหลัก และงบรายจ่าย;", pcol())
                .FontBold = False
                
                Call .FreeLine
                .FontName = sFontName
                .FontSize = sFontSize
                .FontBold = sFontBold
                Call .AddTable("0|>100;", "", "|หน่วย:บาท;", pcol())
                                              
                .StartTable
                .FontName = sFontName
                .FontSize = sFontSize
                .FontBold = sFontBold
                .TableBorder = tbAll
                strprint = "ผลผลิต/โครงการ|จำนวนหน่วยนับ||กิจกรรมหลัก|ประมาณการรายจ่าย|||||ต้นทุนผลผลิตต่อหน่วย;"
                Call .AddTable(COLUMN_FORMAT, "", strprint, pcol())
                strprint = "||||จำนวนเงิน|||||;"
                Call .AddTable(COLUMN_FORMAT, "", strprint, pcol())
                strprint = "|หน่วยนับ|จำนวน||งบบุคลากร|งบดำเนินงาน|งบลงทุน|งบรายจ่ายอื่น|รวม|;"
                Call .AddTable(COLUMN_FORMAT, "", strprint, pcol())
                Call .TableCell(3, tcRowSpan, 1, 1)
                Call .TableCell(2, tcRowSpan, 1, 2)
                Call .TableCell(2, tcColSpan, 1, 2, 2, 2)
                Call .TableCell(3, tcRowSpan, 1, 4)
                Call .TableCell(5, tcColSpan, 1, 5, 1, 9)
                Call .TableCell(5, tcColSpan, 2, 5, 2, 9)
                Call .TableCell(3, tcRowSpan, 1, 10)
                Call .TableCell(7, tcAlign, 1, 1, 3, 10)
                .EndTable
                 
                .StartTable
                .TableBorder = tbColumns
                Call .AddTable(DETAIL_FORMAT, "", "|ผลผลิตที่ 1|||||||||;", pcol())
                strprint = "|การให้เช่าเครื่องจักรกล|วันมาตรฐาน|" & Format_Money(mEST_INCOME / 1000) & "|การบริหารจัดการเครื่องจักรกล|" & Format_Money(mEST_PER_EXP) & "|" & Format_Money(mEST_OPR_EXP) & "|" & Format_Money(Val(mEST_INV_EXP) + Val(mEST_OTH_INV_EXP)) & "|" & Format_Money(mEST_OTH_EXP) & "|" & Format_Money(sTOTAL_EST_EXP) & "|" & Format_Money(sDEMAND_EXP) & ";"
                Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
                Call .TableCell(False, tcFontBold, 1, 2)
                Call .TableCell(True, tcFontUnderline, 1, 2)
                .EndTable

                .StartTable
                .TableBorder = tbAll
                strprint = "|รวมทั้งสิ้น||||" & Format_Money(mEST_PER_EXP) & "|" & Format_Money(mEST_OPR_EXP) & "|" & Format_Money(Val(mEST_INV_EXP) + Val(mEST_OTH_INV_EXP)) & "|" & Format_Money(mEST_OTH_EXP) & "|" & Format_Money(sTOTAL_EST_EXP) & "|" & Format_Money(sDEMAND_EXP) & ";"
                Call .AddTable(DETAIL_FORMAT2, "", strprint, pcol())
                Call .TableCell(True, tcFontBold, 1, 2, 1, 11)
                .EndTable
                
                
                '///////////////////////// Table 3 ////////////////////////////
                .NewPage
                HEADER_FORMAT1 = "^!10|^!6|^!16|^!17|^!51;"
                HEADER_FORMAT2 = "^!10|^!6|^!16|^!17|^!17|!^17|!^17;"
                COLUMN_FORMAT = "^!10|^!6|^!7|!^9|^!7|!^10|^!7|^!10|!^7|!^10|!^7|!^10;"
                DETAIL_FORMAT = "<!10|^!6|>!7|!>9|>!7|!>10|>!7|>!10|!>7|!>10|!>7|!>10;"
                DETAIL_FORMAT2 = "^!10|^!6|>!7|!>9|>!7|!>10|>!7|>!10|!>7|!>10|!>7|!>10;"
                
                .FontName = G_FONTNAMEHEADER
                .FontSize = G_FONTSIZEHEADER
                .FontBold = True
                .TableBorder = tbNone
                
                dblLastY = .currentY
                .FontUnderline = True
                Call .AddTable("<6|<94;", "", "ตารางที่ 3|;", pcol())
                .FontUnderline = False
                
                .currentY = dblLastY
                Call .AddTable("<5|<95;", "", "|กรอบเป้าหมายผลผลิต และประมาณการรายจ่ายล่วงหน้า จำแนกตามผลผลิต;", pcol())
                Call .FreeLine
                
                .FontName = sFontName
                .FontSize = sFontSize
                .FontBold = sFontBold
                
               dblLastY = .currentY
            
               Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
               strprint = "||ประมาณการรายจ่าย|คำขอประมาณการรายจ่าย|ประมาณการรายจ่ายล่วงหน้า;"
               Call .AddTable(HEADER_FORMAT1, "", strprint, pcol())
               Call DrawLineHorizonSpecial(mvsp, pcol(), HEADER_FORMAT1, 5, 5)
               
               strprint = "ผลผลิต/โครงการ|หน่วยนับ|พ.ศ. " & mParam("BUDGET_YEAR") - 1 & "|พ.ศ. " & mParam("BUDGET_YEAR") & "|พ.ศ. " & mParam("BUDGET_YEAR") + 1 & "|พ.ศ. " & mParam("BUDGET_YEAR") + 2 & "|พ.ศ. " & mParam("BUDGET_YEAR") + 3 & ";"
               Call .AddTable(HEADER_FORMAT2, "", strprint, pcol())
               Call DrawLineHorizonSpecial(mvsp, pcol(), HEADER_FORMAT1, 3, 5)
               
               strprint = "||เป้าหมาย|จำนวนเงิน|เป้าหมาย|จำนวนเงิน|เป้าหมาย|จำนวนเงิน|เป้าหมาย|จำนวนเงิน|เป้าหมาย|จำนวนเงิน;"
               Call .AddTable(COLUMN_FORMAT, "", strprint, pcol())
               
               strprint = "||(ปริมาณ)|(บาท)|(ปริมาณ)|(บาท)|(ปริมาณ)|(บาท)|(ปริมาณ)|(บาท)|(ปริมาณ)|(บาท);"
               Call .AddTable(COLUMN_FORMAT, "", strprint, pcol())
               Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
               
               .FontUnderline = True
               Call .AddTable(DETAIL_FORMAT, "", "ผลผลิตที่ 1|||||||||||;", pcol(), "")
               .FontUnderline = False
               
               strprint = "การให้เช่าเครื่องจักรกล|วันมาตรฐาน|" & sNUM_LAST_EST & "|" & Format_Money(mLAST_TOTAL_AMT) & "|" & sNUM_EST_INCOME & "|" & Format_Money(sTOTAL_EST_EXP) & "|" & sNUM_EST_INCOME & "|" & Format_Money(sTOTAL_EST_EXP) & "|" & sNUM_EST_INCOME & "|" & Format_Money(sTOTAL_EST_EXP) & "|" & sNUM_EST_INCOME & "|" & Format_Money(sTOTAL_EST_EXP) & ";"
               Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
               Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
         
               .FontBold = True
               strprint = "รวมทั้งสิ้น|||" & Format_Money(mLAST_TOTAL_AMT) & "||" & Format_Money(sTOTAL_EST_EXP) & "||" & Format_Money(sTOTAL_EST_EXP) & "||" & Format_Money(sTOTAL_EST_EXP) & "||" & Format_Money(sTOTAL_EST_EXP) & ";"
               Call .AddTable(DETAIL_FORMAT2, "", strprint, pcol())
               .FontBold = False
               Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
               Call DrawLineVerticalSpecial(mvsp, pcol(), HEADER_FORMAT1, 1, dblLastY, .currentY)
         
         
                If mParam("BUDGET_MONTH") <> "" Then
                    .Orientation = orPortrait
                    .NewPage
                    '///////////////////////// Table 11 ////////////////////////////

                    sMonth(1) = "ม.ค. "
                    sMonth(2) = "ก.พ. "
                    sMonth(3) = "มี.ค. "
                    sMonth(4) = "เม.ย. "
                    sMonth(5) = "พ.ค. "
                    sMonth(6) = "มิ.ย. "
                    sMonth(7) = "ก.ค. "
                    sMonth(8) = "ส.ค. "
                    sMonth(9) = "ก.ย. "
                    sMonth(10) = "ต.ค. "
                    sMonth(11) = "พ.ย. "
                    sMonth(12) = "ธ.ค. "
                    sDate(1) = "31"
                    If Val(mParam("BUDGET_YEAR") - 543) Mod 4 = 0 Then
                        sDate(2) = "29"
                    Else
                        sDate(2) = "28"
                    End If
                    sDate(3) = "31"
                    sDate(4) = "30"
                    sDate(5) = "31"
                    sDate(6) = "30"
                    sDate(7) = "31"
                    sDate(8) = "31"
                    sDate(9) = "30"
                    sDate(10) = "31"
                    sDate(11) = "30"
                    sDate(12) = "31"
                    If mParam("BUDGET_MONTH") <> "" Then
                       If Val(mParam("BUDGET_MONTH")) >= 10 Then
                          sYear = Right(str$(Val(mParam("BUDGET_YEAR")) - 2), 2)
                       Else
                          sYear = Right(str$(Val(mParam("BUDGET_YEAR")) - 1), 2)
                       End If
                    End If
      
                    HEADER_FORMAT1 = "^!20|^!11|^!54|^!15;"
                    HEADER_FORMAT2 = "^!20|^!11|^!12|^!15|^!12|!^15|!^15;"
                    DETAIL_FORMAT = "<!20|^!11|>!12|!>15|>!12|!>15|>!15;"
                    
                    .FontName = G_FONTNAMEHEADER
                    .FontSize = G_FONTSIZEHEADER
                    .FontBold = True
                    .TableBorder = tbNone
                    
                    dblLastY = .currentY
                    .FontUnderline = True
                    Call .AddTable("<10|<90;", "", "ตารางที่ 11|;", pcol())
                    .FontUnderline = False
                    .currentY = dblLastY
                    Call .AddTable("<8|<92;", "", "|รายละเอียดผลการดำเนินงาน รวมทุกผลิต/โครงการ;", pcol())
                    Call .FreeLine
                    
                    .FontSize = G_FONTSIZEHEADER + 2
                             
                    .FontName = sFontName
                    .FontSize = sFontSize
                    .FontBold = sFontBold
                    
                    dblLastY = .currentY
         
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
                    strprint = "||ผลการดำเนินงานประจำปี งบประมาณ พ.ศ." & str$(Val(mParam("BUDGET_YEAR")) - 1) & "|เป้าหมายผลผลิต;"
                    Call .AddTable(HEADER_FORMAT1, "", strprint, pcol())
                    Call DrawLineHorizonSpecial(mvsp, pcol(), HEADER_FORMAT1, 3, 3)
                    
                    strprint = "ชื่อผลผลิต/โครงการ|หน่วยนับ|เป้าหมาย|ผลผลิตจริง|คาดว่าจะผลิตได้|รวม|(ปริมาณ) ประจำปี;"
                    Call .AddTable(HEADER_FORMAT2, "", strprint, pcol())
                    
                    If Val(mParam("BUDGET_MONTH")) >= 10 And Val(mParam("BUDGET_MONTH")) < 12 Then
                       strprint = "||(ปริมาณ)|ณ " & sDate(Val(mParam("BUDGET_MONTH"))) & " " & sMonth(Val(mParam("BUDGET_MONTH"))) & sYear & "|" & sMonth(Val(mParam("BUDGET_MONTH")) + 1) & Right(str$(Val(mParam("BUDGET_YEAR")) - 2), 2) & " - " & sMonth(9) & Right(str$(Val(mParam("BUDGET_YEAR")) - 1), 2) & "||พ.ศ. " & mParam("BUDGET_YEAR") & ";"
                    ElseIf Val(mParam("BUDGET_MONTH")) = 9 Then
                       strprint = "||(ปริมาณ)|ณ " & sDate(Val(mParam("BUDGET_MONTH"))) & " " & sMonth(Val(mParam("BUDGET_MONTH"))) & sYear & "| - ||พ.ศ. " & mParam("BUDGET_YEAR") & ";"
                    Else
                       strprint = "||(ปริมาณ)|ณ " & sDate(Val(mParam("BUDGET_MONTH"))) & " " & sMonth(Val(mParam("BUDGET_MONTH"))) & sYear & "|" & sMonth((Val(mParam("BUDGET_MONTH")) + 1) Mod 12) & " - " & sMonth(9) & Right(str$(Val(mParam("BUDGET_YEAR")) - 1), 2) & "||พ.ศ. " & mParam("BUDGET_YEAR") & ";"
                    End If
                    Call .AddTable(HEADER_FORMAT2, "", strprint, pcol())
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
         
                    If Val(mParam("BUDGET_MONTH")) = 9 Then
                       strprint = "เวลาให้บริการเช่าเครื่องจักรกล|วันมาตรฐาน|" & sNUM_LAST_EST & "|" & sNUM_RCP & "| - |" & sNUM_LAST_EST & "|" & sNUM_EST_INCOME & ";"
                    Else
                       strprint = "เวลาให้บริการเช่าเครื่องจักรกล|วันมาตรฐาน|" & sNUM_LAST_EST & "|" & sNUM_RCP & "|" & Format_Money(str$(Val(Unformat_Money(sNUM_LAST_EST)) - Val(Unformat_Money(sNUM_RCP))), 0) & "|" & sNUM_LAST_EST & "|" & sNUM_EST_INCOME & ";"
                    End If
                    Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
                    Call DrawLineVerticalSpecial(mvsp, pcol(), HEADER_FORMAT1, 1, dblLastY, .currentY)
                    
                    .FreeLine
                    Call .AddTable("!0|>100;", "", "|หน่วย:บาท;", pcol())
                    '///////////////////////// Table 4 ////////////////////////////
                    HEADER_FORMAT1 = "^!21|^!64|^!15;"
                    HEADER_FORMAT2 = "^!21|^!16|^!16|^!16|^!16|!^15;"
                    DETAIL_FORMAT = "<!21|>!16|>!16|!>16|>!16|!>15;"
                    DETAIL_FORMAT2 = "^!21|>!16|>!16|!>16|>!16|!>15;"
                    
                    .FontName = G_FONTNAMEHEADER
                    .FontSize = G_FONTSIZEHEADER + 2
                       
                    .FontName = sFontName
                    .FontSize = sFontSize
                    .FontBold = sFontBold
         
                     dblLastY = .currentY
                     j = 0
                     
                                          
                     Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
                     strprint = "|ประมาณการรายจ่าย ประจำปีงบประมาณ พ.ศ." & str$(Val(mParam("BUDGET_YEAR")) - 1) & "|ประมาณการรายจ่าย;"
                     Call .AddTable(HEADER_FORMAT1, "", strprint, pcol())
                     Call DrawLineHorizonSpecial(mvsp, pcol(), HEADER_FORMAT1, 2, 2)
                     
                     strprint = "รายจ่าย|แผน|จ่ายจริง|คาดว่าจะจ่าย+ผูกพัน|รวม|ปีงบประมาณ;"
                     Call .AddTable(HEADER_FORMAT2, "", strprint, pcol())
                     
                     If Val(mParam("BUDGET_MONTH")) >= 10 And Val(mParam("BUDGET_MONTH")) < 12 Then
                        strPrint1 = sMonth(Val(mParam("BUDGET_MONTH")) + 1) & Right(str$(Val(mParam("BUDGET_YEAR")) - 2), 2) & " - " & sMonth(9) & Right(str$(Val(mParam("BUDGET_YEAR")) - 1), 2)
                     ElseIf Val(mParam("BUDGET_MONTH")) = 9 Then
                        strPrint1 = "-"
                     Else
                        strPrint1 = sMonth((Val(mParam("BUDGET_MONTH")) + 1) Mod 12) & "- " & sMonth(9) & Right(str$(Val(mParam("BUDGET_YEAR")) - 1), 2)
                     End If
            
                     strprint = "||ณ " & sDate(Val(mParam("BUDGET_MONTH"))) & " " & sMonth(Val(mParam("BUDGET_MONTH"))) & sYear & "|" & strPrint1 & "||พ.ศ. " & mParam("BUDGET_YEAR") & ";"
                     Call .AddTable(HEADER_FORMAT2, "", strprint, pcol())
                     Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
         
                    For i = 1 To mCArray.ItemCount
                       If mCArray(i, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_P Then
                          strType = "1"
                       ElseIf mCArray(i, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then
                          strType = "2"
                       ElseIf mCArray(i, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then
                          strType = "3"
                       ElseIf mCArray(i, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_H Then
                          strType = "4"
                       ElseIf mCArray(i, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then
                          strType = "5"
                       End If
                       If chkType <> strType Then
                          j = 0
                          chkType = strType
                       End If
                       If j = 0 Then
                          .FontBold = True
                          If Val(mParam("BUDGET_MONTH")) = 9 Then
                             strprint = "" & strType & ". " & mCArray(i, COL.C_ACC_GROUP_NAME) & "|" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_USED_AMT)) & "| - |" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_EST_AMT)) & ";"
                          Else
                             strprint = "" & strType & ". " & mCArray(i, COL.C_ACC_GROUP_NAME) & "|" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_USED_AMT)) & "|" & Format_Money(str$(Val(mCArray(i, COL.C_PLAN_AMT)) - Val(mCArray(i, COL.C_USED_AMT)))) & "|" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_EST_AMT)) & ";"
                          End If
                          Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "0.90|0|0|0|0|0")
                          .FontBold = False
                          sTOTAL_AMOUNT(0) = str$(Val(sTOTAL_AMOUNT(0)) + Val(mCArray(i, COL.C_PLAN_AMT)))
                          sTOTAL_AMOUNT(1) = str$(Val(sTOTAL_AMOUNT(1)) + Val(mCArray(i, COL.C_USED_AMT)))
                          sTOTAL_AMOUNT(2) = str$(Val(sTOTAL_AMOUNT(2)) + Val(mCArray(i, COL.C_PLAN_AMT)) - Val(mCArray(i, COL.C_USED_AMT)))
                          sTOTAL_AMOUNT(3) = sTOTAL_AMOUNT(0)
                          sTOTAL_AMOUNT(4) = str$(Val(sTOTAL_AMOUNT(4)) + Val(mCArray(i, COL.C_EST_AMT)))
                          If Val(mParam("BUDGET_MONTH")) = 9 Then sTOTAL_AMOUNT(2) = 0
                       ElseIf j > 0 Then
                          If Val(mParam("BUDGET_MONTH")) = 9 Then
                             strprint = "  " & strType & "." & str$(j) & " " & mCArray(i, COL.C_ACC_GROUP_NAME) & "|" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_USED_AMT)) & "| - |" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_EST_AMT)) & ";"
                          Else
                             strprint = "  " & strType & "." & str$(j) & " " & mCArray(i, COL.C_ACC_GROUP_NAME) & "|" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_USED_AMT)) & "|" & Format_Money(str$(Val(mCArray(i, COL.C_PLAN_AMT)) - Val(mCArray(i, COL.C_USED_AMT)))) & "|" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_EST_AMT)) & ";"
                          End If
                          Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "0.90|0|0|0|0|0")
                       End If
                       
                       Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
                       j = j + 1
                    Next i
                    .FontBold = True
                    strprint = "รวมทั้งสิ้น|" & Format_Money(sTOTAL_AMOUNT(0)) & "|" & Format_Money(sTOTAL_AMOUNT(1)) & "|" & Format_Money(sTOTAL_AMOUNT(2)) & "|" & Format_Money(sTOTAL_AMOUNT(3)) & "|" & Format_Money(sTOTAL_AMOUNT(4)) & ";"
                    Call .AddTable(DETAIL_FORMAT2, "", strprint, pcol())
                    .FontBold = False
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
                    Call DrawLineVerticalSpecial(mvsp, pcol(), HEADER_FORMAT1, 1, dblLastY, .currentY)
                End If
  
            Case 122
                '///////////////////////// Table 2 ////////////////////////////
                HEADER_FORMAT1 = "^!11|^!15|^!14|^!50|^!10;"
                COLUMN_FORMAT = "^!11|^!7|^!8|^!14|^!10|^!10|^!10|^!10|^!10|^!10;"
                DETAIL_FORMAT = "!0|<!11|^!7|>!8|<!14|>!10|>!10|>!10|>!10|>!10|>!10;"
                DETAIL_FORMAT2 = "!0|^!11|^!7|>!8|^!14|>!10|>!10|>!10|>!10|>!10|>!10;"
                .FontName = G_FONTNAMEHEADER
                .FontSize = G_FONTSIZEHEADER
                
                .FontBold = True
                .FontUnderline = True
                .text = "ตารางที่ 2"
                .FontUnderline = False
                Call .AddTable("<5|<95;", "", "|ประมาณการรายจ่าย  ประจำปีงบประมาณ พ.ศ. " & mParam("BUDGET_YEAR") & " จำแนกตามผลผลิต/โครงการ กิจกรรมหลัก และงบรายจ่าย;", pcol())
                .FontBold = False
                
                Call .FreeLine
                .FontName = sFontName
                .FontSize = sFontSize
                .FontBold = sFontBold
                Call .AddTable("0|>100;", "", "|หน่วย:บาท;", pcol())
                                              
                .StartTable
                .FontName = sFontName
                .FontSize = sFontSize
                .FontBold = sFontBold
                .TableBorder = tbAll
                strprint = "ผลผลิต/โครงการ|จำนวนหน่วยนับ||กิจกรรมหลัก|ประมาณการรายจ่าย|||||ต้นทุนผลผลิตต่อหน่วย;"
                Call .AddTable(COLUMN_FORMAT, "", strprint, pcol())
                strprint = "||||จำนวนเงิน|||||;"
                Call .AddTable(COLUMN_FORMAT, "", strprint, pcol())
                strprint = "|หน่วยนับ|จำนวน||งบบุคลากร|งบดำเนินงาน|งบลงทุน|งบรายจ่ายอื่น|รวม|;"
                Call .AddTable(COLUMN_FORMAT, "", strprint, pcol())
                Call .TableCell(3, tcRowSpan, 1, 1)
                Call .TableCell(2, tcRowSpan, 1, 2)
                Call .TableCell(2, tcColSpan, 1, 2, 2, 2)
                Call .TableCell(3, tcRowSpan, 1, 4)
                Call .TableCell(5, tcColSpan, 1, 5, 1, 9)
                Call .TableCell(5, tcColSpan, 2, 5, 2, 9)
                Call .TableCell(3, tcRowSpan, 1, 10)
                Call .TableCell(7, tcAlign, 1, 1, 3, 10)
                .EndTable
                 
                .StartTable
                .TableBorder = tbColumns
                Call .AddTable(DETAIL_FORMAT, "", "|ผลผลิตที่ 1|||||||||;", pcol())
                strprint = "|การให้เช่าเครื่องจักรกล|วันมาตรฐาน|" & Format_Money(mEST_INCOME / 1000) & "|การบริหารจัดการเครื่องจักรกล|" & Format_Money(mEST_PER_EXP) & "|" & Format_Money(mEST_OPR_EXP) & "|" & Format_Money(Val(mEST_INV_EXP) + Val(mEST_OTH_INV_EXP)) & "|" & Format_Money(mEST_OTH_EXP) & "|" & Format_Money(sTOTAL_EST_EXP) & "|" & Format_Money(sDEMAND_EXP) & ";"
                Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
                Call .TableCell(False, tcFontBold, 1, 2)
                Call .TableCell(True, tcFontUnderline, 1, 2)
                .EndTable

                .StartTable
                .TableBorder = tbAll
                strprint = "|รวมทั้งสิ้น||||" & Format_Money(mEST_PER_EXP) & "|" & Format_Money(mEST_OPR_EXP) & "|" & Format_Money(Val(mEST_INV_EXP) + Val(mEST_OTH_INV_EXP)) & "|" & Format_Money(mEST_OTH_EXP) & "|" & Format_Money(sTOTAL_EST_EXP) & "|" & Format_Money(sDEMAND_EXP) & ";"
                Call .AddTable(DETAIL_FORMAT2, "", strprint, pcol())
                Call .TableCell(True, tcFontBold, 1, 2, 1, 11)
                .EndTable
                 

         
         Case 123
                '///////////////////////// Table 3 ////////////////////////////
                HEADER_FORMAT1 = "^!10|^!6|^!16|^!17|^!51;"
                HEADER_FORMAT2 = "^!10|^!6|^!16|^!17|^!17|!^17|!^17;"
                COLUMN_FORMAT = "^!10|^!6|^!7|!^9|^!7|!^10|^!7|^!10|!^7|!^10|!^7|!^10;"
                DETAIL_FORMAT = "<!10|^!6|>!7|!>9|>!7|!>10|>!7|>!10|!>7|!>10|!>7|!>10;"
                DETAIL_FORMAT2 = "^!10|^!6|>!7|!>9|>!7|!>10|>!7|>!10|!>7|!>10|!>7|!>10;"
                
                .FontName = G_FONTNAMEHEADER
                .FontSize = G_FONTSIZEHEADER
                .FontBold = True
                
                dblLastY = .currentY
                .FontUnderline = True
                Call .AddTable("<6|<94;", "", "ตารางที่ 3|;", pcol())
                .FontUnderline = False
                
                .currentY = dblLastY
                Call .AddTable("<5|<95;", "", "|กรอบเป้าหมายผลผลิต และประมาณการรายจ่ายล่วงหน้า จำแนกตามผลผลิต;", pcol())
                Call .FreeLine
                
                .FontName = sFontName
                .FontSize = sFontSize
                .FontBold = sFontBold
                .TableBorder = tbNone
               dblLastY = .currentY
            
               Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
               strprint = "||ประมาณการรายจ่าย|คำขอประมาณการรายจ่าย|ประมาณการรายจ่ายล่วงหน้า;"
               Call .AddTable(HEADER_FORMAT1, "", strprint, pcol())
               Call DrawLineHorizonSpecial(mvsp, pcol(), HEADER_FORMAT1, 5, 5)
               
               strprint = "ผลผลิต/โครงการ|หน่วยนับ|พ.ศ. " & mParam("BUDGET_YEAR") - 1 & "|พ.ศ. " & mParam("BUDGET_YEAR") & "|พ.ศ. " & mParam("BUDGET_YEAR") + 1 & "|พ.ศ. " & mParam("BUDGET_YEAR") + 2 & "|พ.ศ. " & mParam("BUDGET_YEAR") + 3 & ";"
               Call .AddTable(HEADER_FORMAT2, "", strprint, pcol())
               Call DrawLineHorizonSpecial(mvsp, pcol(), HEADER_FORMAT1, 3, 5)
               
               strprint = "||เป้าหมาย|จำนวนเงิน|เป้าหมาย|จำนวนเงิน|เป้าหมาย|จำนวนเงิน|เป้าหมาย|จำนวนเงิน|เป้าหมาย|จำนวนเงิน;"
               Call .AddTable(COLUMN_FORMAT, "", strprint, pcol())
               
               strprint = "||(ปริมาณ)|(บาท)|(ปริมาณ)|(บาท)|(ปริมาณ)|(บาท)|(ปริมาณ)|(บาท)|(ปริมาณ)|(บาท);"
               Call .AddTable(COLUMN_FORMAT, "", strprint, pcol())
               Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
               
               .FontUnderline = True
               Call .AddTable(DETAIL_FORMAT, "", "ผลผลิตที่ 1|||||||||||;", pcol(), "")
               .FontUnderline = False
               
               strprint = "การให้เช่าเครื่องจักรกล|วันมาตรฐาน|" & sNUM_LAST_EST & "|" & Format_Money(mLAST_TOTAL_AMT) & "|" & sNUM_EST_INCOME & "|" & Format_Money(sTOTAL_EST_EXP) & "|" & sNUM_EST_INCOME & "|" & Format_Money(sTOTAL_EST_EXP) & "|" & sNUM_EST_INCOME & "|" & Format_Money(sTOTAL_EST_EXP) & "|" & sNUM_EST_INCOME & "|" & Format_Money(sTOTAL_EST_EXP) & ";"
               Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
               Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
         
               .FontBold = True
               strprint = "รวมทั้งสิ้น|||" & Format_Money(mLAST_TOTAL_AMT) & "||" & Format_Money(sTOTAL_EST_EXP) & "||" & Format_Money(sTOTAL_EST_EXP) & "||" & Format_Money(sTOTAL_EST_EXP) & "||" & Format_Money(sTOTAL_EST_EXP) & ";"
               Call .AddTable(DETAIL_FORMAT2, "", strprint, pcol())
               .FontBold = False
               Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
               Call DrawLineVerticalSpecial(mvsp, pcol(), HEADER_FORMAT1, 1, dblLastY, .currentY)
        
         Case 124
                If mParam("BUDGET_MONTH") <> "" Then
                    .Orientation = orPortrait
                    '///////////////////////// Table 11 ////////////////////////////

                    sMonth(1) = "ม.ค. "
                    sMonth(2) = "ก.พ. "
                    sMonth(3) = "มี.ค. "
                    sMonth(4) = "เม.ย. "
                    sMonth(5) = "พ.ค. "
                    sMonth(6) = "มิ.ย. "
                    sMonth(7) = "ก.ค. "
                    sMonth(8) = "ส.ค. "
                    sMonth(9) = "ก.ย. "
                    sMonth(10) = "ต.ค. "
                    sMonth(11) = "พ.ย. "
                    sMonth(12) = "ธ.ค. "
                    sDate(1) = "31"
                    If Val(mParam("BUDGET_YEAR") - 543) Mod 4 = 0 Then
                        sDate(2) = "29"
                    Else
                        sDate(2) = "28"
                    End If
                    sDate(3) = "31"
                    sDate(4) = "30"
                    sDate(5) = "31"
                    sDate(6) = "30"
                    sDate(7) = "31"
                    sDate(8) = "31"
                    sDate(9) = "30"
                    sDate(10) = "31"
                    sDate(11) = "30"
                    sDate(12) = "31"
                    If mParam("BUDGET_MONTH") <> "" Then
                       If Val(mParam("BUDGET_MONTH")) >= 10 Then
                          sYear = Right(str$(Val(mParam("BUDGET_YEAR")) - 2), 2)
                       Else
                          sYear = Right(str$(Val(mParam("BUDGET_YEAR")) - 1), 2)
                       End If
                    End If
      
                    HEADER_FORMAT1 = "^!20|^!11|^!54|^!15;"
                    HEADER_FORMAT2 = "^!20|^!11|^!12|^!15|^!12|!^15|!^15;"
                    DETAIL_FORMAT = "<!20|^!11|>!12|!>15|>!12|!>15|>!15;"
                    
                    .FontName = G_FONTNAMEHEADER
                    .FontSize = G_FONTSIZEHEADER
                    .FontBold = True
                    .TableBorder = tbNone
                    
                    dblLastY = .currentY
                    .FontUnderline = True
                    Call .AddTable("<10|<90;", "", "ตารางที่ 11|;", pcol())
                    .FontUnderline = False
                    .currentY = dblLastY
                    Call .AddTable("<8|<92;", "", "|รายละเอียดผลการดำเนินงาน รวมทุกผลิต/โครงการ;", pcol())
                    Call .FreeLine
                    
                    .FontSize = G_FONTSIZEHEADER + 2
                             
                    .FontName = sFontName
                    .FontSize = sFontSize
                    .FontBold = sFontBold
                    
                    dblLastY = .currentY
         
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
                    strprint = "||ผลการดำเนินงานประจำปี งบประมาณ พ.ศ." & str$(Val(mParam("BUDGET_YEAR")) - 1) & "|เป้าหมายผลผลิต;"
                    Call .AddTable(HEADER_FORMAT1, "", strprint, pcol())
                    Call DrawLineHorizonSpecial(mvsp, pcol(), HEADER_FORMAT1, 3, 3)
                    
                    strprint = "ชื่อผลผลิต/โครงการ|หน่วยนับ|เป้าหมาย|ผลผลิตจริง|คาดว่าจะผลิตได้|รวม|(ปริมาณ) ประจำปี;"
                    Call .AddTable(HEADER_FORMAT2, "", strprint, pcol())
                    
                    If Val(mParam("BUDGET_MONTH")) >= 10 And Val(mParam("BUDGET_MONTH")) < 12 Then
                       strprint = "||(ปริมาณ)|ณ " & sDate(Val(mParam("BUDGET_MONTH"))) & " " & sMonth(Val(mParam("BUDGET_MONTH"))) & sYear & "|" & sMonth(Val(mParam("BUDGET_MONTH")) + 1) & Right(str$(Val(mParam("BUDGET_YEAR")) - 2), 2) & " - " & sMonth(9) & Right(str$(Val(mParam("BUDGET_YEAR")) - 1), 2) & "||พ.ศ. " & mParam("BUDGET_YEAR") & ";"
                    ElseIf Val(mParam("BUDGET_MONTH")) = 9 Then
                       strprint = "||(ปริมาณ)|ณ " & sDate(Val(mParam("BUDGET_MONTH"))) & " " & sMonth(Val(mParam("BUDGET_MONTH"))) & sYear & "| - ||พ.ศ. " & mParam("BUDGET_YEAR") & ";"
                    Else
                       strprint = "||(ปริมาณ)|ณ " & sDate(Val(mParam("BUDGET_MONTH"))) & " " & sMonth(Val(mParam("BUDGET_MONTH"))) & sYear & "|" & sMonth((Val(mParam("BUDGET_MONTH")) + 1) Mod 12) & " - " & sMonth(9) & Right(str$(Val(mParam("BUDGET_YEAR")) - 1), 2) & "||พ.ศ. " & mParam("BUDGET_YEAR") & ";"
                    End If
                    Call .AddTable(HEADER_FORMAT2, "", strprint, pcol())
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
         
                    If Val(mParam("BUDGET_MONTH")) = 9 Then
                       strprint = "เวลาให้บริการเช่าเครื่องจักรกล|วันมาตรฐาน|" & sNUM_LAST_EST & "|" & sNUM_RCP & "| - |" & sNUM_LAST_EST & "|" & sNUM_EST_INCOME & ";"
                    Else
                       strprint = "เวลาให้บริการเช่าเครื่องจักรกล|วันมาตรฐาน|" & sNUM_LAST_EST & "|" & sNUM_RCP & "|" & Format_Money(str$(Val(Unformat_Money(sNUM_LAST_EST)) - Val(Unformat_Money(sNUM_RCP))), 0) & "|" & sNUM_LAST_EST & "|" & sNUM_EST_INCOME & ";"
                    End If
                    Call .AddTable(DETAIL_FORMAT, "", strprint, pcol())
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
                    Call DrawLineVerticalSpecial(mvsp, pcol(), HEADER_FORMAT1, 1, dblLastY, .currentY)
                    
                    .FreeLine
                    Call .AddTable("!0|>100;", "", "|หน่วย:บาท;", pcol())
                    '///////////////////////// Table 4 ////////////////////////////
                    HEADER_FORMAT1 = "^!21|^!64|^!15;"
                    HEADER_FORMAT2 = "^!21|^!16|^!16|^!16|^!16|!^15;"
                    DETAIL_FORMAT = "<!21|>!16|>!16|!>16|>!16|!>15;"
                    DETAIL_FORMAT2 = "^!21|>!16|>!16|!>16|>!16|!>15;"
                    
                    .FontName = G_FONTNAMEHEADER
                    .FontSize = G_FONTSIZEHEADER + 2
                       
                    .FontName = sFontName
                    .FontSize = sFontSize
                    .FontBold = sFontBold
         
                     dblLastY = .currentY
                     j = 0
                     
                                          
                     Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
                     strprint = "|ประมาณการรายจ่าย ประจำปีงบประมาณ พ.ศ." & str$(Val(mParam("BUDGET_YEAR")) - 1) & "|ประมาณการรายจ่าย;"
                     Call .AddTable(HEADER_FORMAT1, "", strprint, pcol())
                     Call DrawLineHorizonSpecial(mvsp, pcol(), HEADER_FORMAT1, 2, 2)
                     
                     strprint = "รายจ่าย|แผน|จ่ายจริง|คาดว่าจะจ่าย+ผูกพัน|รวม|ปีงบประมาณ;"
                     Call .AddTable(HEADER_FORMAT2, "", strprint, pcol())
                     
                     If Val(mParam("BUDGET_MONTH")) >= 10 And Val(mParam("BUDGET_MONTH")) < 12 Then
                        strPrint1 = sMonth(Val(mParam("BUDGET_MONTH")) + 1) & Right(str$(Val(mParam("BUDGET_YEAR")) - 2), 2) & " - " & sMonth(9) & Right(str$(Val(mParam("BUDGET_YEAR")) - 1), 2)
                     ElseIf Val(mParam("BUDGET_MONTH")) = 9 Then
                        strPrint1 = "-"
                     Else
                        strPrint1 = sMonth((Val(mParam("BUDGET_MONTH")) + 1) Mod 12) & "- " & sMonth(9) & Right(str$(Val(mParam("BUDGET_YEAR")) - 1), 2)
                     End If
            
                     strprint = "||ณ " & sDate(Val(mParam("BUDGET_MONTH"))) & " " & sMonth(Val(mParam("BUDGET_MONTH"))) & sYear & "|" & strPrint1 & "||พ.ศ. " & mParam("BUDGET_YEAR") & ";"
                     Call .AddTable(HEADER_FORMAT2, "", strprint, pcol())
                     Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
         
                    For i = 1 To mCArray.ItemCount
                       If mCArray(i, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_P Then
                          strType = "1"
                       ElseIf mCArray(i, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then
                          strType = "2"
                       ElseIf mCArray(i, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then
                          strType = "3"
                       ElseIf mCArray(i, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_H Then
                          strType = "4"
                       ElseIf mCArray(i, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then
                          strType = "5"
                       End If
                       If chkType <> strType Then
                          j = 0
                          chkType = strType
                       End If
                       If j = 0 Then
                          .FontBold = True
                          If Val(mParam("BUDGET_MONTH")) = 9 Then
                             strprint = "" & strType & ". " & mCArray(i, COL.C_ACC_GROUP_NAME) & "|" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_USED_AMT)) & "| - |" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_EST_AMT)) & ";"
                          Else
                             strprint = "" & strType & ". " & mCArray(i, COL.C_ACC_GROUP_NAME) & "|" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_USED_AMT)) & "|" & Format_Money(str$(Val(mCArray(i, COL.C_PLAN_AMT)) - Val(mCArray(i, COL.C_USED_AMT)))) & "|" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_EST_AMT)) & ";"
                          End If
                          Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "0.9|0|0|0|0|0")
                          .FontBold = False
                          sTOTAL_AMOUNT(0) = str$(Val(sTOTAL_AMOUNT(0)) + Val(mCArray(i, COL.C_PLAN_AMT)))
                          sTOTAL_AMOUNT(1) = str$(Val(sTOTAL_AMOUNT(1)) + Val(mCArray(i, COL.C_USED_AMT)))
                          sTOTAL_AMOUNT(2) = str$(Val(sTOTAL_AMOUNT(2)) + Val(mCArray(i, COL.C_PLAN_AMT)) - Val(mCArray(i, COL.C_USED_AMT)))
                          sTOTAL_AMOUNT(3) = sTOTAL_AMOUNT(0)
                          sTOTAL_AMOUNT(4) = str$(Val(sTOTAL_AMOUNT(4)) + Val(mCArray(i, COL.C_EST_AMT)))
                          If Val(mParam("BUDGET_MONTH")) = 9 Then sTOTAL_AMOUNT(2) = 0
                       ElseIf j > 0 Then
                          If Val(mParam("BUDGET_MONTH")) = 9 Then
                             strprint = "  " & strType & "." & str$(j) & " " & mCArray(i, COL.C_ACC_GROUP_NAME) & "|" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_USED_AMT)) & "| - |" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_EST_AMT)) & ";"
                          Else
                             strprint = "  " & strType & "." & str$(j) & " " & mCArray(i, COL.C_ACC_GROUP_NAME) & "|" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_USED_AMT)) & "|" & Format_Money(str$(Val(mCArray(i, COL.C_PLAN_AMT)) - Val(mCArray(i, COL.C_USED_AMT)))) & "|" & Format_Money(mCArray(i, COL.C_PLAN_AMT)) & "|" & Format_Money(mCArray(i, COL.C_EST_AMT)) & ";"
                          End If
                          Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "0.9|0|0|0|0|0")
                       End If
                       
                       Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
                       j = j + 1
                    Next i
                    .FontBold = True
                    strprint = "รวมทั้งสิ้น|" & Format_Money(sTOTAL_AMOUNT(0)) & "|" & Format_Money(sTOTAL_AMOUNT(1)) & "|" & Format_Money(sTOTAL_AMOUNT(2)) & "|" & Format_Money(sTOTAL_AMOUNT(3)) & "|" & Format_Money(sTOTAL_AMOUNT(4)) & ";"
                    Call .AddTable(DETAIL_FORMAT2, "", strprint, pcol())
                    .FontBold = False
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "100;", 1, 1)
                    Call DrawLineVerticalSpecial(mvsp, pcol(), HEADER_FORMAT1, 1, dblLastY, .currentY)
            End If
  
         End Select
  
         'Call PrintOverlayPageNo(mvsp)
         
      .EndDoc

      
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub


Private Sub mvsp_EndPage()
   'Call PrintFooterGlobal(mvsp, SCREEN_ID)
End Sub

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strTmp As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strFormat As String
   Dim strprint As String
   Dim dblLastCurY As Long
   Call PrintHeader
   
   
   With mvsp
      'strFormat = "^100|;"
      'strPrint = "การคำนวณต้นทุนผลผลิค" & vbCrLf & "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|;"
      
'      .StartTable
'      Call .AddTable(strFormat, "", strPrint, pcol)
'      Call .TableCell(20, tcFontSize, 1, 1)
'      Call .TableCell(True, tcFontBold, 1, 1)
'      .EndTable
'
'      .FreeLine
   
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
Dim sTableHead As String
Dim HEADER_FORMAT1 As String
Dim HEADER_FORMAT2 As String
Dim dblLastY As Double

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub








