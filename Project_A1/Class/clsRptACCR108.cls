VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR108"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR108"
Private Const SCREEN_ID = "ACCR108"
Private Const TITLE_NAME = "รายงานสรุปผลการใช้จ่ายเงินนอกงบประมาณประจำปี"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"

Private mCArray As CgrdArray
Private mCArray_Detail As CgrdArray
Private mCArray_Tranf As CgrdArray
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
Private mCollection As Collection
Private mCollection2 As Collection
Dim stmp As String
Dim tmpArray As CgrdArray
Dim tmpArray2 As CgrdArray

Dim Rowcount As Long
Dim tmpi As Long
Dim tmphead As String

Private Enum COL
RECORD_COUNT
SEQ
mm
PLAN_PO_AMT
RESULT_PO_AMT
PLAN_I_AMT
RESULT_I_AMT
Cnt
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
Dim cls2 As clsPipeData
Dim Rowcount As Long
Dim rowCount2 As Long
Dim strYear As String
Dim strSpace As String

GetData = False

   
   Set mCArray_Detail = New CgrdArray
   Set mCArray_Tranf = New CgrdArray
   Set mCArray = New CgrdArray
   Call mCArray.init(COL.count)
   Set cls = New clsPipeData
   Set mCollection = New Collection
   Set mCollection2 = New Collection
   Set tmpArray2 = New CgrdArray
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_RepACCR108", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   


 '   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.SEQ, "SEQ")
   Call cls.SetValue(COL.mm, "MM")
   Call cls.SetValue(COL.PLAN_PO_AMT, "PLAN_PO_AMT")
   Call cls.SetValue(COL.PLAN_I_AMT, "PLAN_I_AMT")
   Call cls.SetValue(COL.RESULT_PO_AMT, "RESULT_PO_AMT")
   Call cls.SetValue(COL.RESULT_I_AMT, "RESULT_I_AMT")

'    'Output
   strYear = mParam("BUDGET_YEAR")
   
   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.SEQ) = cls.GetValue(COL.SEQ)
      pData(COL.mm) = cls.GetValue(COL.mm)
      
      strSpace = " "
      If val(pData(COL.mm)) = 11 Then strSpace = ""
      
      If val(pData(COL.mm)) >= 10 Then
         pData(COL.mm) = LongMonthTH(pData(COL.mm)) & strSpace & Right$(str(val(strYear) - 1), 2)
      Else
         pData(COL.mm) = LongMonthTH(pData(COL.mm)) & strSpace & Right$(strYear, 2)
      End If
      pData(COL.PLAN_PO_AMT) = cls.GetValue(COL.PLAN_PO_AMT)
      pData(COL.PLAN_I_AMT) = cls.GetValue(COL.PLAN_I_AMT)
      pData(COL.RESULT_PO_AMT) = cls.GetValue(COL.RESULT_PO_AMT)
      pData(COL.RESULT_I_AMT) = cls.GetValue(COL.RESULT_I_AMT)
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
Dim strPrint As String
Dim pCol() As Long
Dim tmpDate As String
Dim strDate As String
Dim oldReqname As String
Dim count As Long
Dim tmpTotal As String
Dim tmpBG As String

Dim haveF As Boolean
Dim haveG As Boolean

Dim tmpPrintJ As Double
Dim tmpPrintK As Double
Dim tmpPrintL As Double

Dim tmpF As Double
Dim tmpG As Double
Dim tmpH As Double
Dim tmpi As Double
Dim tmpJ As Double
Dim tmpK As Double
Dim tmpL As Double
Dim tmpM As Double

Dim sumA As Double
Dim sumB As Double
Dim sumC As Double
Dim sumD As Double
Dim SumE As Double
Dim sumF As Double
Dim sumG As Double
Dim sumH As Double
Dim SumI As Double
Dim sumJ As Double
Dim sumK As Double
Dim sumL As Double
Dim sumM As Double
Dim sumX As Double
Dim sumZ As Double

Dim tmpType As String
Dim tmpNum As Double
Dim Osum As Double
Dim Tsum As Double



      C_HEAD_FILE_FORMAT = "^100|;"
      COLUMN_FORMAT = "!0|^7|^8|^8|^8|^8|^8|^8|^8|^5|^9|^9|^9|^!5;"
      COLUMN_FORMAT2 = "!0|^7|^16|^16|^16|^13|^18|^!14;"
      DETAIL_FORMAT = "!0|<7|>8|>8|>8|>8|>8|>8|>8|>5|>9|>9|>9|>!5;"


     With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 12 'G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         count = 1
         
          .TableBorder = tbAll
          .FontBold = G_FONTBOLDDETAIL
        For i = 1 To mCArray.ItemCount
           
           haveF = False
           haveG = False
           tmpPrintJ = 0
           tmpPrintK = 0
           tmpPrintL = 0
           
           tmpF = val(mCArray(i, COL.PLAN_PO_AMT)) + val(mCArray(i, COL.PLAN_I_AMT))
           tmpG = val(mCArray(i, COL.RESULT_PO_AMT)) + val(mCArray(i, COL.RESULT_I_AMT))
           If mCArray(i, COL.PLAN_PO_AMT) <> "0" Or mCArray(i, COL.PLAN_I_AMT) <> "0" Then haveF = True
           If mCArray(i, COL.RESULT_PO_AMT) <> "0" Or mCArray(i, COL.RESULT_I_AMT) <> "0" Then haveG = True
           
           tmpH = tmpG - tmpF
           tmpi = 0
           
           If haveF Or haveG Then
                If tmpH <> 0 And tmpF <> 0 Then tmpi = (tmpH / tmpF) * 100
           End If
           
           tmpJ = tmpJ + tmpF
           tmpK = tmpK + tmpG
           
           If haveF Then
                tmpPrintJ = tmpJ
                sumJ = tmpPrintJ
           End If
           
           If haveG Then
                tmpPrintK = tmpK
                sumK = tmpPrintK
           End If
           
           If haveF Or haveG Then
                tmpL = tmpK - tmpJ
                
                If Not haveF Then tmpPrintJ = tmpJ
                
                If Not haveG Then tmpPrintK = tmpK
                
                tmpPrintL = tmpL
                sumL = tmpPrintL
           End If
         
           tmpM = 0
           If haveF Or haveG Then
                If tmpL <> 0 And tmpJ <> 0 Then tmpM = (tmpL / tmpJ) * 100
           End If
           
           strPrint = "|" & _
                            mCArray(i, COL.mm) & "|" & _
                            Format_Money(mCArray(i, COL.PLAN_PO_AMT)) & "|" & _
                            Format_Money(mCArray(i, COL.RESULT_PO_AMT)) & "|" & _
                            Format_Money(mCArray(i, COL.PLAN_I_AMT)) & "|" & _
                            Format_Money(mCArray(i, COL.RESULT_I_AMT)) & "|" & _
                            Format_Money(str(tmpF)) & "|" & _
                            Format_Money(str(tmpG)) & "|" & _
                            Format_Money(str(tmpH)) & "|" & _
                            Format_Money(str(tmpi)) & "|" & _
                            Format_Money(str(tmpPrintJ)) & "|" & _
                            Format_Money(str(tmpPrintK)) & "|" & _
                            Format_Money(str(tmpPrintL)) & "|" & _
                            Format_Money(str(tmpM))

         Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.9|0.9|0.9|0.9|0.9|0.9|0.9|0.9|0.9|0.9|0.9|0.9|0.9")
         
         sumB = sumB + mCArray(i, COL.PLAN_PO_AMT)
         sumC = sumC + mCArray(i, COL.RESULT_PO_AMT)
         sumD = sumD + mCArray(i, COL.PLAN_I_AMT)
         SumE = SumE + mCArray(i, COL.RESULT_I_AMT)
         sumF = sumF + tmpF
         sumG = sumG + tmpG
         sumH = sumH + tmpH
         
        Next i
         
         .FontBold = True
         Call .StartTable
         sumX = 0
         If sumF <> 0 Then sumX = (sumH / sumF) * 100
         sumZ = 0
         If sumJ <> 0 Then sumZ = (sumL / sumJ) * 100
         strPrint = "|รวม|" & _
                            Format_Money(str(sumB)) & "|" & _
                            Format_Money(str(sumC)) & "|" & _
                            Format_Money(str(sumD)) & "|" & _
                            Format_Money(str(SumE)) & "|" & _
                            Format_Money(str(sumF)) & "|" & _
                            Format_Money(str(sumG)) & "|" & _
                            Format_Money(str(sumH)) & "|" & _
                            Format_Money(str(sumX)) & "|" & _
                            Format_Money(str(sumJ)) & "|" & _
                            Format_Money(str(sumK)) & "|" & _
                            Format_Money(str(sumL)) & "|" & _
                            Format_Money(str(sumZ))
         
         Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.9|0.9|0.9|0.9|0.9|0.9|0.9|0.9|1|0.9|0.9|0.9|1")
         Call .TableCell(taCenterMiddle, tcAlign, 1, 2)
         Call .EndTable
         
         
        
      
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
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
End Sub

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle
   Dim sHeader1 As String
   Dim sHeader2 As String
   Dim sHeader3 As String
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strTmp As String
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
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP


'      Call .AddTable("^100|;", "", "สรุปผลการใช้จ่ายเงินนอกงบประมาณประจำปี |;", pCol())
'
'      .StartTable
'         Call .AddTable("^30|^40|>30|;", "", "|ปีงบประมาณ  " & mParam("BUDGET_YEAR") & "|;", pCol())
'
'         Call .TableCell(False, tcFontBold, 1, 3)
'         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
'      .EndTable
'      Call .AddTable("^100|;", "", "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|;", pCol())

      sHeader1 = "สรุปผลการใช้จ่ายเงินนอกงบประมาณประจำปี"
      sHeader2 = "ประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
      sHeader3 = "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง"

      Call PrintReportHeader(mvsp, sHeader1, sHeader2, sHeader3, pHeaderSize1:=.FontSize, fmtHeader1:="<0|^100|>0;", fmtHeader3:="<20|^60|>20;")
      
      
      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      Call PrintHeader
      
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


Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim intFSize As Integer
Dim strFName As String
Dim blnFBold As Boolean
Dim strPrint  As String
Dim sTableHead As String

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub

   With mvsp
      strFName = .FontName
      intFSize = .FontSize
      blnFBold = .FontBold
      tbdTemp = .TableBorder
   
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = True
      .TableBorder = tbColumns
      
      Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT, 1, 14)
      strPrint = "|เดือน|รายจ่ายประจำ|รายจ่ายลงทุน|รวมแผน/ผลการใช้จ่าย|สูง(ต่ำ)/แผน|แผน/ผลสะสม|สูง(ต่ำ)/แผนสะสม"
      Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pCol(), "")
      strPrint = "||แผน|ผล|แผน|ผล|แผน|ผล|บาท|%|แผน|ผล|บาท|%"
      Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT, 3, 14)
      Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
      Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT, 1, 14)
   
      .FontName = strFName
      .FontSize = intFSize
      .FontBold = blnFBold
      .TableBorder = tbdTemp
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub












