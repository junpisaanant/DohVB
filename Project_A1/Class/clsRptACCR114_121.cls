VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR114_121"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR114_121"
Private Const SCREEN_ID = "ACCR114_121"
Private Const TITLE_NAME = "รายงานการคำนวณต้นทุนผลผลิต (ตารางที่ 1 - 8)"
Private Const C_ORIENTATION = orPortrait

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"
Private DETAIL_FORMAT2 As String '= "^!10|^!50|<!20|^!20;"
Private DETAIL_FORMAT3 As String '= "^!10|^!50|<!20|^!20;"


Private mCArray As CgrdArray
Private mCArray_Detail As CgrdArray
Private mCArray_Detail2 As CgrdArray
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
Private mCollection As Collection
Dim sACCOUNT_SUBCODE As String
Dim sFUND_CODE As String

Dim Rowcount As Long
Dim rowCount2 As Long
Dim rowCount3 As Long
Dim tmpi As Long
Dim tmphead As String


Private Enum COL
    BUDGET_YEAR
    EST_INCOME
    EST_PER_EXP
    EST_OPR_EXP
    EST_INV_EXP
    EST_OTH_INV_EXP
    EST_OTH_EXP
    EST_REMARK
    CREATE_USER
    CREATE_DATETIME
    UPDATE_USER
    UPDATE_DATETIME
    count
End Enum

Private Enum col_det
PER_AMT
OPR_AMT_CASH
OPR_AMT_NON_CASH
INV_AMT
OTH_INV_AMT
OTH_AMT
count
End Enum

Private Enum col_det2
RECORD_COUNT
NO
MAIN_ORG
RATIO_PER
RATIO_OPR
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
Dim cls2 As clsPipeData
Dim cls3 As clsPipeData
Dim Rowcount As Long
Dim rowCount2 As Long
Dim rowCount3 As Long
Dim tmpArray As CgrdArray
Dim tmpArray2 As CgrdArray
Dim sBGtype As String



GetData = False

   Set mCArray_Detail = New CgrdArray
   Set mCArray_Detail2 = New CgrdArray
   Set mCArray = New CgrdArray
   Call mCArray.init(COL.count)
   Call mCArray_Detail.init(col_det.count)
   Call mCArray_Detail2.init(col_det2.count)
   
   Set mCollection = New Collection
   Set tmpArray2 = New CgrdArray
   
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_RepACCR114_121", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   

 '   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   rowCount2 = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT3"))
   rowCount3 = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT2"))
   
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   Set cls3 = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls2.init(gSaSc, columnpipe, rowCount2, col_det.count, rcode)
   Call cls3.init(gSaSc, columnpipe, rowCount3, col_det2.count, rcode)
   


   Call cls.SetValue(COL.BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.EST_INCOME, "EST_INCOME")
   Call cls.SetValue(COL.EST_PER_EXP, "EST_PER_EXP")
   Call cls.SetValue(COL.EST_OPR_EXP, "EST_OPR_EXP")
   Call cls.SetValue(COL.EST_INV_EXP, "EST_INV_EXP")
   Call cls.SetValue(COL.EST_OTH_INV_EXP, "EST_OTH_INV_EXP")
   Call cls.SetValue(COL.EST_OTH_EXP, "EST_OTH_EXP")
   Call cls.SetValue(COL.EST_REMARK, "REMARK")
   Call cls.SetValue(COL.CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.UPDATE_DATETIME, "UPDATE_DATETIME")

   Call cls2.SetValue(col_det.PER_AMT, "PER_AMT")
   Call cls2.SetValue(col_det.OPR_AMT_CASH, "OPR_AMT_CASH")
   Call cls2.SetValue(col_det.OPR_AMT_NON_CASH, "OPR_AMT_NON_CASH")
   Call cls2.SetValue(col_det.INV_AMT, "INV_AMT")
   Call cls2.SetValue(col_det.INV_AMT, "OTH_INV_AMT")
   Call cls2.SetValue(col_det.INV_AMT, "OTH_AMT")
   
   Call cls3.SetValue(col_det2.NO, "NO")
   Call cls3.SetValue(col_det2.MAIN_ORG, "MAIN_ORG")
   Call cls3.SetValue(col_det2.RATIO_PER, "RATIO_PER")
   Call cls3.SetValue(col_det2.RATIO_OPR, "RATIO_OPR")
   

'    'Output
   For i = 0 To Rowcount - 1
      ReDim pData(0 To COL.count) As String
      pData(COL.BUDGET_YEAR) = cls.GetValue(COL.BUDGET_YEAR)
      pData(COL.EST_INCOME) = cls.GetValue(COL.EST_INCOME)
      pData(COL.EST_PER_EXP) = cls.GetValue(COL.EST_PER_EXP)
      pData(COL.EST_OPR_EXP) = cls.GetValue(COL.EST_OPR_EXP)
      pData(COL.EST_INV_EXP) = cls.GetValue(COL.EST_INV_EXP)
      pData(COL.EST_OTH_INV_EXP) = cls.GetValue(COL.EST_OTH_INV_EXP)
      pData(COL.EST_OTH_EXP) = cls.GetValue(COL.EST_OTH_EXP)
      pData(COL.EST_REMARK) = cls.GetValue(COL.EST_REMARK)
      pData(COL.CREATE_USER) = cls.GetValue(COL.CREATE_USER)
      pData(COL.CREATE_DATETIME) = cls.GetValue(COL.CREATE_DATETIME)
      pData(COL.UPDATE_USER) = cls.GetValue(COL.UPDATE_USER)
      pData(COL.UPDATE_DATETIME) = cls.GetValue(COL.UPDATE_DATETIME)
      mCArray.Add pData
   Next i

   For i = 0 To rowCount2 - 1
      ReDim pData(0 To col_det.count) As String
      pData(col_det.PER_AMT) = cls2.GetValue(col_det.PER_AMT)
      pData(col_det.OPR_AMT_CASH) = cls2.GetValue(col_det.OPR_AMT_CASH)
      pData(col_det.OPR_AMT_NON_CASH) = cls2.GetValue(col_det.OPR_AMT_NON_CASH)
      pData(col_det.INV_AMT) = cls2.GetValue(col_det.INV_AMT)
      pData(col_det.OTH_INV_AMT) = cls2.GetValue(col_det.OTH_INV_AMT)
      pData(col_det.OTH_AMT) = cls2.GetValue(col_det.OTH_AMT)
      mCArray_Detail.Add pData
   Next i

   For i = 0 To rowCount3 - 1
      ReDim pData(0 To col_det2.count) As String
      pData(col_det2.RECORD_COUNT) = cls3.GetValue(col_det2.RECORD_COUNT)
      pData(col_det2.NO) = cls3.GetValue(col_det2.NO)
      pData(col_det2.MAIN_ORG) = cls3.GetValue(col_det2.MAIN_ORG)
      pData(col_det2.RATIO_PER) = cls3.GetValue(col_det2.RATIO_PER)
      pData(col_det2.RATIO_OPR) = cls3.GetValue(col_det2.RATIO_OPR)
      mCArray_Detail2.Add pData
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
    Dim strprint As String
    Dim strFormat As String
    Dim pcol() As Long
    Dim tmpDate As String
    Dim strDate As String
    Dim oldReqname As String
    Dim count As Long
    Dim tmpBG As String
    Dim tmpVoucher As String
    Dim Asum As Double
    Dim Bsum As Double
    Dim Csum As Double
    Dim Dsum As Double
    Dim tmpY As Double
    Dim tmpNum As Double
    Dim strTmp As String
    Dim dblTmp1 As Double
    Dim dblTmp2 As Double
    Dim dblTmp3 As Double
    Dim dStartDrawY As Double
    Dim dEndDrawY As Double



      C_HEAD_FILE_FORMAT = "^100|;"
      COLUMN_FORMAT = "20|50|15|15;"
      COLUMN_FORMAT2 = "!0|^50|^20|^!30;"
      
      DETAIL_FORMAT = "!0|<15|^10|<20|^10|^10|^10|^12|>!13;"
      DETAIL_FORMAT2 = "^70|>30;"
      DETAIL_FORMAT3 = "^20|80;"

     With mvsp
      .Orientation = C_ORIENTATION
      If mParam("SERVICE") = "119" Or mParam("SERVICE") = "121" Then .Orientation = orLandscape
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
        '/////////////////////////////////StartDoc//////////////////////////////////////
        .StartDoc (True)
        
        .TableBorder = tbNone
        
        .FontName = G_FONTNAMETOP
        .FontSize = G_FONTSIZETOP + 4
        .FontBold = G_FONTBOLDTOP
        
        Select Case mParam("SERVICE")
            Case 114, "ALL"
                Call .AddTable("^100|;", "", "การคำนวณต้นทุนผลผลิต|;", pcol())
                Call .AddTable("^100|;", "", "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง|;", pcol())
                Call .FreeLine
        End Select
      
        .FontSize = G_FONTSIZETOP - 4
        .FontBold = G_FONTBOLDDETAIL
      
        .FontName = G_FONTNAMEDETAIL
        .FontSize = 12
        .FontBold = G_FONTBOLDDETAIL
        .TableBorder = tbAll
        count = 1
         
        Select Case mParam("SERVICE")
            Case 114
                    ' Table 1 ================================================
                    
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    .text = "ตารางที่ 1"
                    .FontUnderline = False
                    strprint = "|ระบุผลผลิต /หน่วยนับ /ประมาณ /กิจกรรม|"
                    Call .AddTable_MAdj("<7|<92|;", strprint, pcol(), "")
                    .FontBold = False
 
                    .TableBorder = tbAll
                    strprint = "ชื่อผลผลิต|หน่วยนับ|ปริมาณ|กิจกรรม"
                    Call .AddTable_MAdj("^30|^15|^25|^30;", strprint, pcol(), "")
           
                    For i = 1 To mCArray.ItemCount
                        strprint = "การให้เช่าเครื่องจักรกล|วันมาตรฐาน|" & Format_Money(val(mCArray(i, COL.EST_INCOME)) / 1000) & "|การบริหารจัดการเครื่องจักรกล"
                        Call .AddTable_MAdj("<30|^15|>25|<30;", strprint, pcol(), "")
                    Next i
        
                   .FreeLine

                   ' Table 2 ================================================
                   
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    .text = "ตารางที่ 2"
                    .FontUnderline = False
                    strprint = "|กำหนดหน่วยงานหลัก /หน่วยงานสนับสนุน|"
                    Call .AddTable_MAdj("<7|<93|;", strprint, pcol(), "")
                    .FontBold = False
                    
                     .TableBorder = tbAll
                    strprint = "หน่วยงานหลัก|หน่วยงานสนับสนุน"
                    Call .AddTable_MAdj("^50|^50;", strprint, pcol(), "")
                    
                    For i = 1 To mCArray_Detail2.ItemCount
                        strprint = mCArray_Detail2(i, col_det2.MAIN_ORG) & "|"
                        Call .AddTable_MAdj("<50|<50;", strprint, pcol(), "")
                    Next i
                
           
           Case 116
           
                    ' Table 3 ================================================
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    .text = "ตารางที่ 3"
                    .FontUnderline = False
                    strprint = "|ข้อมูลค่าใช้จ่าย (จากงบการเงิน) ของปีงบประมาณ พ.ศ. " & mParam("BUDGET_YEAR") - 2 & " (ย้อนหลัง 2 ปี ก่อนปีที่ขอ) จำแนกตามงบรายจ่าย|"
                    Call .AddTable_MAdj("<7|<93|;", strprint, pcol(), "")
                    .FontBold = False
                    
                    .TableBorder = tbAll
                    .StartTable
                    strprint = "|งบบุคลากร|งบดำเนินงาน||งบลงทุน|รวมทั้งสิ้น"
                    Call .AddTable_MAdj("^!0|^20|^20|^20|^20|^!20;", strprint, pcol(), "")
                    Call .TableCell(2, tcRowSpan, 1, 2, 1, 2)
                    Call .TableCell(2, tcRowSpan, 1, 5, 1, 5)
                    Call .TableCell(2, tcRowSpan, 1, 6, 1, 6)
                    Call .TableCell(2, tcColSpan, 1, 3, 1, 3)
                    Call .TableCell(7, tcAlign, 1, 2)
                    Call .TableCell(7, tcAlign, 1, 5)
                    Call .TableCell(7, tcAlign, 1, 6)
                    strprint = "||ค่าใช้จ่ายเงินสด|ไม่เป็นเงินสด||"
                    Call .AddTable_MAdj("^!0|^20|^20|^20|^20|^!20;", strprint, pcol(), "")

                    .EndTable
                    
                    .TableBorder = tbAll
                    
                    For i = 1 To mCArray_Detail.ItemCount
                        strprint = "|" & Format_Money(mCArray_Detail(i, col_det.PER_AMT)) & "|" & _
                                Format_Money(mCArray_Detail(i, col_det.OPR_AMT_CASH)) & "|" & _
                                Format_Money(mCArray_Detail(i, col_det.OPR_AMT_NON_CASH)) & "|" & _
                                Format_Money(val(mCArray_Detail(i, col_det.INV_AMT)) + val(mCArray_Detail(i, col_det.OTH_INV_AMT))) & "|" & _
                                Format_Money(val(mCArray_Detail(i, col_det.PER_AMT)) + val(mCArray_Detail(i, col_det.OPR_AMT_CASH)) + val(mCArray_Detail(i, col_det.OPR_AMT_NON_CASH)) + val(mCArray_Detail(i, col_det.INV_AMT)))
                        Call .AddTable_MAdj("^!0|>20|>20|>20|>20|>!20;", strprint, pcol(), "")
                    Next i
                     .FreeLine
                     
                     .TableBorder = tbNone
                     strprint = "กรณีตัวอย่าง|"
                     Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                     strprint = "1. ในกรณีนี้จัดทำคำขอประมาณการรายจ่ายประจำปีงบประมาณ พ.ศ. " & _
                                    mParam("BUDGET_YEAR") & " ให้ใช้ข้อมูลรายจ่ายจริงของ|"
                     Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                     strprint = "    ปีงบประมาณ พ.ศ. " & val(mParam("BUDGET_YEAR")) - 2 & " เป็นปีฐานในการคำนวณ|"
                     Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                     strprint = "2. ค่าใช้จ่ายที่ไม่เป็นเงินสด เช่น ค่าเสื่อมราคาสินทรัพย์ ขาดทุนจากการตัดบัญชีทรัพย์สินเนื่องจากทรัพย์สินสูญหาย|"
                     Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                     strprint = "3. งบลงทุน ให้แสดงค่าใช้จ่ายที่เกิดขึ้นจริงของปีงบประมาณที่นำมาคำนวณ|"
                     Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                     
          Case 117
                    ' Table 4 ================================================
                    
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    .text = "ตารางที่ 4"
                    .FontUnderline = False
                    strprint = "|กระจายค่าใช้จ่ายเข้าหน่วยงานหลักและหน่วยงานสนับสนุน (ข้อมูลจากตารางที่ 3)|"
                    Call .AddTable_MAdj("<7|<93|;", strprint, pcol(), "")
                    .FontBold = False
                                        
                     strFormat = "^!0|^30|^10|^20|^10|^20;"
                    .TableBorder = tbAll
                    .StartTable
                    
                    strprint = "|หน่วยงาน|ค่าใช้จ่าย|||;"
                    Call .AddTable_MAdj(strFormat, strprint, pcol(), "")
                    strprint = "||งบบุคลากร||งบดำเนินงาน|;"
                    Call .AddTable_MAdj(strFormat, strprint, pcol(), "")
                    strprint = "||สัดส่วน" & vbCrLf & "(%)|จำนวนเงิน" & vbCrLf & "(บาท)|สัดส่วน" & vbCrLf & "(%)|จำนวนเงิน" & vbCrLf & "(บาท);"
                    Call .AddTable_MAdj(strFormat, strprint, pcol(), "")
                    
                    Call .TableCell(4, tcRowSpan, 1, 2, 4, 2)
                    Call .TableCell(taCenterMiddle, tcAlign, 1, 2)
                    Call .TableCell(4, tcColSpan, 1, 3, 1, 6)
                    Call .TableCell(taCenterMiddle, tcAlign, 1, 3)
                    Call .TableCell(2, tcColSpan, 2, 3, 2, 4)
                    Call .TableCell(taCenterMiddle, tcAlign, 2, 3)
                    Call .TableCell(2, tcColSpan, 2, 5, 2, 6)
                    Call .TableCell(taCenterMiddle, tcAlign, 2, 6)
                    
                    .EndTable
                    
                    .TableBorder = tbAll
                    tmpNum = 0
                    Asum = 0
                    Bsum = 0
                    Dsum = 0
                    Csum = 0
                    
                    For i = 1 To mCArray_Detail2.ItemCount

                        tmpNum = tmpNum + 1
                        If i = 1 Then
                            strprint = "|หน่วยงานหลัก|||||;"
                            .TableBorder = tbColumns
                            .FontBold = True
                            strFormat = "^!0|^30|>10|>20|>10|>20|^!0;"
                            dStartDrawY = .currentY
                            Call .AddTable_MAdj(strFormat, strprint, pcol(), "")
                            .FontBold = False
                        End If
                        strFormat = "^!0|<30|>10|>20|>10|>20;"
                        strprint = "|" & tmpNum & ". "
                        strprint = strprint & mCArray_Detail2(i, col_det2.MAIN_ORG) & "|" & _
                                Format_Money(mCArray_Detail2(i, col_det2.RATIO_PER)) & "|" & _
                                Format_Money(val(mCArray_Detail(1, col_det.PER_AMT)) * val(mCArray_Detail2(i, col_det2.RATIO_PER)) / 100) & "|" & _
                                Format_Money(mCArray_Detail2(i, col_det2.RATIO_OPR)) & "|" & _
                                Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100) & ";"
                        
                        Call .AddTable_MAdj(strFormat, strprint, pcol(), "")
                        .TableBorder = tbAll
                        Asum = Asum + val(mCArray_Detail2(i, col_det2.RATIO_PER))
                        Bsum = Bsum + (val(mCArray_Detail(1, col_det.PER_AMT)) * val(mCArray_Detail2(i, col_det2.RATIO_PER)) / 100)
                        Csum = Csum + val(mCArray_Detail2(i, col_det2.RATIO_OPR))
                        Dsum = Dsum + (SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100)

                        If i = 1 Then
                           Call DrawLineVerticalSpecial(mvsp, pcol(), strFormat, 7, dStartDrawY, .currentY)
                        End If
                    Next i
                    
                    Call .AddTable_MAdj(strFormat, "|||||;", pcol(), "")
                    .FontBold = True
                    strprint = "|รวมค่าใช้จ่ายทั้งสิ้น|" & _
                         Format_Money(str(Asum)) & "|" & Format_Money(str(Bsum)) & "|" & _
                         Format_Money(str(Csum)) & "|" & Format_Money(str(Dsum)) & ";"
                    strFormat = "^!0|^30|>10|>20|>10|>20;"
                    Call .AddTable_MAdj(strFormat, strprint, pcol(), "")
                    .FontBold = False
                     
                     .TableBorder = tbNone
                     .FontUnderline = True
                     .FreeLine
                     dblTmp3 = .currentY
                     strprint = "หมายเหตุ|"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
                     .currentY = dblTmp3
                     .FontUnderline = False
                     strprint = "|1. คำนวณค่าใช้จ่ายเฉพาะงบบุคลากร และงบดำเนินงาน (เฉพาะส่วนที่เป็นค่าใช้จ่ายเงินสด) ไม่รวมงบลงทุน"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
                     strprint = "|    และงบรายจ่ายอื่น"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
                     strprint = "|2. การกำหนดสัดส่วน (%) ค่าใช้จ่ายเข้าหน่วยงานหลักและหน่วยงานสนับสนุนตามสัดส่วนภาระงาน"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
                     strprint = "|    ผลรวมของสัดส่วนค่าใช้จ่ายจะเท่ากับ 100% ของแต่ละงบรายจ่าย"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
                     
            Case 118
                    ' Table 5 ================================================
                    Asum = 0
                    Bsum = 0
                    Dsum = 0
                    Csum = 0
                    
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    .text = "ตารางที่ 5"
                    .FontUnderline = False
                    strprint = "|แสดงการกระจายต้นทุนของหน่วยงานสนับสนุนเข้าหน่วยงานหลักตามสัดส่วนภาระงาน (%) (ข้อมูลจากตารางที่ 4)|"
                    Call .AddTable_MAdj("<7|<93|;", strprint, pcol(), "")
                    .FontBold = False

                     .TableBorder = tbColumns

                     dStartDrawY = .currentY
                     .StartTable
                        Call .AddTable_MAdj("^!0|^40|^30|^!30;", "|หน่วยงานหลัก||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^40|^30|^!30;", "|||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^40|^15|^15|^15|^!15;", "|||||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^40|^15|^15|^15|^!15;", "|||||;", pcol(), "")
                        
                        Call .TableCell(4, tcRowSpan, 1, 2, 4, 2)
                        Call .TableCell(taCenterMiddle, tcAlign, 1, 2)
                     .EndTable
                     
                     .currentY = dStartDrawY
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
                    strprint = "||ต้นทุนของหน่วยงานหลัก|รวมต้นทุนของหน่วยงานหลัก"
                    Call .AddTable_MAdj("^!0|^40|^30|^!30;", strprint, pcol(), "")
                    Call .AddTable_MAdj("^!0|^40|^30|^!30;", "||(จากตารางที่ 4)|", pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^40|^30|^!30;", 3, 4)
                    strprint = "||งบบุคลากร|งบดำเนินงาน|งบบุคลากร|งบดำเนินงาน"
                    Call .AddTable_MAdj("^!0|^40|^15|^15|^15|^!15;", strprint, pcol(), "")
                    strprint = "||(บาท)|(บาท)|(บาท)|(บาท)"
                    Call .AddTable_MAdj("^!0|^40|^15|^15|^15|^!15;", strprint, pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
           
           
                    .TableBorder = tbAll
                    tmpNum = 0
                    For i = 1 To mCArray_Detail2.ItemCount
                        tmpNum = tmpNum + 1
                        strprint = "|" & tmpNum & ". "
                        strprint = strprint & mCArray_Detail2(i, col_det2.MAIN_ORG) & "|" & _
                                Format_Money(val(mCArray_Detail(1, col_det.PER_AMT)) * val(mCArray_Detail2(i, col_det2.RATIO_PER)) / 100) & "|" & _
                                Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100) & "|" & _
                                Format_Money(val(mCArray_Detail(1, col_det.PER_AMT)) * val(mCArray_Detail2(i, col_det2.RATIO_PER)) / 100) & "|" & _
                                Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100)
                        
                        Call .AddTable_MAdj("^!0|<40|>15|>15|>15|>!15;", strprint, pcol(), "")
                        Asum = Asum + val(mCArray_Detail(1, col_det.PER_AMT)) * val(mCArray_Detail2(i, col_det2.RATIO_PER)) / 100
                        Bsum = Bsum + (SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100)
                        Csum = Csum + val(mCArray_Detail(1, col_det.PER_AMT)) * val(mCArray_Detail2(i, col_det2.RATIO_PER)) / 100
                        Dsum = Dsum + (SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100)
                    Next i
           
                    Call .AddTable_MAdj("^!0|<40|>15|>15|>15|>!15;", "|||||", pcol(), "")
                    .FontBold = True
                    strprint = "|รวมทั้งสิ้น|" & _
                                    Format_Money(str(Asum)) & "|" & Format_Money(str(Bsum)) & "|" & _
                                    Format_Money(str(Csum)) & "|" & Format_Money(str(Dsum))
                    Call .AddTable_MAdj("^!0|^40|>15|>15|>15|>!15;", strprint, pcol(), "")
                    .FontBold = False
                    
                    .TableBorder = tbNone
                    .FontUnderline = True
                    .FreeLine
                    dblTmp3 = .currentY
                    
                     strprint = "หมายเหตุ|"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
                     .currentY = dblTmp3
                     .FontUnderline = False
                     strprint = "|กำหนดสัดส่วน (%) ค่าใช้จ่ายของหน่วยงานสนับสนุนเข้าหน่วยงานหลัก จากการให้บริการของหน่วยงานสนับสนุน"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
                     strprint = "|แก่หน่วยงานหลัก"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
           
           Case 119
                    ' Table 6 ================================================
                    .Orientation = orLandscape
                    
                    Asum = 0
                    Bsum = 0
                    Dsum = 0
                    Csum = 0
                              
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    .text = "ตารางที่ 6"
                    .FontUnderline = False
                    strprint = "|แสดงการปันส่วนต้นทุนของหน่วยงานหลักหลังรับต้นทุนจากหน่วยสนับสนุนเข้าสู่กิจกรรม(ข้อมูลจากตารางที่ 5)|"
                    Call .AddTable_MAdj("<5|<95|;", strprint, pcol(), "")
                    .FontBold = False
                    
                    .TableBorder = tbColumns
                    
                    dStartDrawY = .currentY
                     .StartTable
                        Call .AddTable_MAdj("^!0|^25|^25|^30|^!20;", "|หน่วยงานหลัก|||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^25|^25|^30|^!20;", "||||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^25|^25|^30|^!20;", "||||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^25|^12|^13|^15|^15|^10|^!10;", "|||||||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^25|^12|^13|^5|^10|^5|^10|^10|^!10;", "|||||||||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^25|^12|^13|^5|^10|^5|^10|^10|^!10;", "|||||||||;", pcol(), "")
                        
                        Call .TableCell(6, tcRowSpan, 1, 2, 6, 2)
                        Call .TableCell(taCenterMiddle, tcAlign, 1, 2)
                     .EndTable
                     
                     .currentY = dStartDrawY
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
                    strprint = "||ต้นทุนของหน่วยงานหลัก|กิจกรรมที่ 1|รวมต้นทุน"
                    Call .AddTable_MAdj("^!0|^25|^25|^30|^!20;", strprint, pcol(), "")
                    strprint = "||หลังรับต้นทุนจากหน่วยงานสนับสนุน|ชื่อ  การบริหารจัดการเครื่องจักรกล|หน่วยงาน"
                    Call .AddTable_MAdj("^!0|^25|^25|^30|^!20;", strprint, pcol(), "")
                    Call .AddTable_MAdj("^!0|^25|^25|^30|^!20;", "||(จากตารางที่ 5)||", pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^25|^25|^30|^!20;", 3, 5)
                    strprint = "||งบบุคลากร|งบดำเนินงาน|งบบุคลากร|งบดำเนินงาน|งบบุคลากร|งบดำเนินงาน"
                    Call .AddTable_MAdj("^!0|^25|^12|^13|^15|^15|^10|^!10;", strprint, pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^25|^12|^13|^5|^10|^5|^10|^10|^!10;", 5, 8)
                    strprint = "||(บาท)|(บาท)|สัดส่วน|จำนวนเงิน|สัดส่วน|จำนวนเงิน|(บาท)|(บาท)"
                    Call .AddTable_MAdj("^!0|^25|^12|^13|^5|^10|^5|^10|^10|^!10;", strprint, pcol(), "")
                    strprint = "||||%|(บาท)|%|(บาท)||"
                    Call .AddTable_MAdj("^!0|^25|^12|^13|^5|^10|^5|^10|^10|^!10;", strprint, pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
                    
                    .TableBorder = tbAll
                    tmpNum = 0
                    For i = 1 To mCArray_Detail2.ItemCount
                        tmpNum = tmpNum + 1
                        strprint = "|" & tmpNum & ". "
                        strprint = strprint & mCArray_Detail2(i, col_det2.MAIN_ORG) & "|" & _
                        Format_Money(val(mCArray_Detail2(i, col_det2.RATIO_PER)) * val(mCArray_Detail(1, col_det.PER_AMT)) / 100) & "|" & _
                        Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100) & "|" & _
                        Format_Money(val(mCArray_Detail2(i, col_det2.RATIO_PER))) & "|" & _
                        Format_Money(val(mCArray_Detail2(i, col_det2.RATIO_PER)) * val(mCArray_Detail(1, col_det.PER_AMT)) / 100) & "|" & _
                        Format_Money(val(mCArray_Detail2(i, col_det2.RATIO_OPR))) & "|" & _
                        Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100) & "|" & _
                        Format_Money(val(mCArray_Detail2(i, col_det2.RATIO_PER)) * val(mCArray_Detail(1, col_det.PER_AMT)) / 100) & "|" & _
                        Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100)
                        
                        Asum = Asum + (val(mCArray_Detail2(i, col_det2.RATIO_PER)) * val(mCArray_Detail(1, col_det.PER_AMT)) / 100)
                        Bsum = Bsum + (SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100)
                        Call .AddTable_MAdj("^!0|<25|>12|>13|>5|>10|>5|>10|>10|>!10;", strprint, pcol(), "")
                    Next i
           
                    Call .AddTable_MAdj("^!0|^25|>12|>13|>5|>10|>5|>10|>10|>!10;", "|||||||||", pcol(), "")
                     
                     .FontBold = True
                    strprint = "|รวมต้นทุนกิจกรรม|" & _
                                    Format_Money(str(Asum)) & "|" & Format_Money(str(Bsum)) & "|" & _
                                    "|" & Format_Money(str(Asum)) & "|" & "|" & Format_Money(str(Bsum)) & "|" & _
                                    Format_Money(str(Asum)) & "|" & Format_Money(str(Bsum))
                    Call .AddTable_MAdj("^!0|^25|>12|>13|>5|>10|>5|>10|>10|>!10;", strprint, pcol(), "")
                    .FontBold = False
           
           Case 120
                    ' Table 7 ================================================
                    .Orientation = orPortrait
                    
                    Asum = 0
                    Bsum = 0
                               
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    .text = "ตารางที่ 7"
                    .FontUnderline = False
                    strprint = "|แสดงการเชื่อมโยงต้นทุนกิจกรรมเข้าสู่ผลผลิต|"
                    Call .AddTable_MAdj("<7|<93|;", strprint, pcol(), "")
                    .FontBold = False
                    .TableBorder = tbColumns
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
                    strprint = "||ต้นทุนกิจกรรม (จากตารางที่ 6)|"
                    Call .AddTable_MAdj("^!0|^40|^30|^!30;", strprint, pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^40|^30|^!30;", 3, 3)
                    strprint = "|ชื่อกิจกรรม|งบบุคลากร|งบดำเนินงาน|ต้นทุนผลผลิต"
                    Call .AddTable_MAdj("^!0|^40|^15|^15|^!30;", strprint, pcol(), "")
                    strprint = "||(บาท)|(บาท)|ชื่อการให้เช่าเครื่องจักรกล"
                    Call .AddTable_MAdj("^!0|^40|^15|^15|^!30;", strprint, pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
                 
                    .TableBorder = tbAll
                    strprint = "|การบริหารจัดการเครื่องจักรกล|" & Format_Money(mCArray_Detail(1, col_det.PER_AMT)) & _
                    "|" & Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH)))) & "|" & _
                    Format_Money(val(mCArray_Detail(1, col_det.PER_AMT)) + SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))))
                    Call .AddTable_MAdj("^!0|<40|>15|>15|>!30;", strprint, pcol(), "")
                    
                    Call .AddTable_MAdj("^!0|^40|>15|>15|>!30;", "||||-", pcol(), "")
                    
                    .FontBold = True
                    strprint = "|รวม|" & Format_Money(mCArray_Detail(1, col_det.PER_AMT)) & _
                    "|" & Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH)))) & "|" & _
                    Format_Money(val(mCArray_Detail(1, col_det.PER_AMT)) + SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))))
                    Call .AddTable_MAdj("^!0|^40|>15|>15|>!30;", strprint, pcol(), "")
                    
                    strprint = "|||รวมต้นทุนผลผลิต (บาท / วันมาตรฐาน )|" & Format_Money(val(mCArray_Detail(1, col_det.PER_AMT)) + SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))))
                    Call .AddTable_MAdj("^!0|^0|^0|>70|>!30;", strprint, pcol(), "")
                    strprint = "|||ปริมาณผลผลิต (วันมาตรฐาน )|" & Format_Money(val(mCArray(1, COL.EST_INCOME)) / 1000)
                    Call .AddTable_MAdj("^!0|^0|^0|>70|>!30;", strprint, pcol(), "")
                    strprint = "|||หน่วยนับ|บาท /วันมาตรฐาน"
                    Call .AddTable_MAdj("^!0|^0|^0|>70|>!30;", strprint, pcol(), "")
                    
                    dblTmp1 = val(mCArray_Detail(1, col_det.PER_AMT)) + SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH)))
                    dblTmp2 = val(mCArray(1, COL.EST_INCOME)) / 1000
                    If dblTmp2 = 0 Then
                        dblTmp3 = 0
                    Else
                        dblTmp3 = dblTmp1 / dblTmp2
                    End If
                  
                    strprint = "|||ต้นทุนผลผลิต/หน่วย|" & Format_Money(str(dblTmp3))
                    Call .AddTable_MAdj("^!0|^0|^0|>70|>!30;", strprint, pcol(), "")
                    .FontBold = False
                    
                    .TableBorder = tbNone
                    .FreeLine
                    .FontUnderline = True
                    strprint = "หมายเหตุ|"
                     Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                     dblTmp3 = .currentY
                     .FontUnderline = False
                     strprint = "|ต้นทุนผลผลิต/หน่วย|=||;"
                     Call .AddTable_MAdj("<8|<15|^7|>14|<56;", strprint, pcol(), "")
                     .currentY = dblTmp3
                     .FontUnderline = True
                     strprint = "|||รวมต้นทุนผลผลิต|;"
                     Call .AddTable_MAdj("<8|<15|^7|>14|<56;", strprint, pcol(), "")
                     .FontUnderline = False
                     strprint = "|||ปริมาณผลผลิต|;"
                     Call .AddTable_MAdj("<8|<15|^7|>14|<56;", strprint, pcol(), "")
           
           Case 121
                    ' Table 8 ================================================
                    .Orientation = orLandscape
                    
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    .text = "ตารางที่ 8"
                    .FontUnderline = False
                    strprint = "|การแสดงยอดรวมประมาณต้นทุนผลผลิต เพื่อใช้กรอกแบบฟอร์มคำขอประมาณการรายจ่ายประจำปีงบประมาณ พ.ศ. " & mParam("BUDGET_YEAR") & " (ปีที่ขออนุมัติ)|"
                    Call .AddTable_MAdj("<5|<95|;", strprint, pcol(), "")
                    .FontBold = False
                    
                    .TableBorder = tbColumns
                    
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
                    strprint = "||ประมาณต้นทุนกิจกรรม|"
                    Call .AddTable_MAdj("^!0|^18|^72|^!10;", strprint, pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^18|^72|^!10;", 3, 3)
                    strprint = "||งบบุคลากร|งบดำเนินงาน|||"
                    Call .AddTable_MAdj("^!0|^18|^27|^27|^9|^9|^!10;", strprint, pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^18|^27|^27|^9|^9|^!10;", 3, 4)
                    strprint = "|ชื่อกิจกรรม|วงเงินจาก|ปรับเพิ่ม/|รวมคำขอ|วงเงินจาก|ปรับเพิ่ม/|รวมคำขอ|งบลงทุน|งบรายจ่ายอื่น|ต้นทุนผลผลิตที่ 1"
                    .StartTable
                    Call .AddTable_MAdj("^!0|^18|^9|^9|^9|^9|^9|^9|^9|^9|^!10;", strprint, pcol(), "")
                    Call .TableCell(True, tcFontBold, 1, 3)
                    Call .TableCell(True, tcFontBold, 1, 5)
                    Call .TableCell(True, tcFontBold, 1, 6)
                    Call .TableCell(True, tcFontBold, 1, 8)
                    Call .TableCell(True, tcFontBold, 1, 11)
                    .EndTable
                    
                    .StartTable
                    strprint = "||ตารางที่ 7|(ลด)|ประมาณการ|ตารางที่ 7|(ลด)|ประมาณการ|(บาท)|(บาท)|"
                    Call .AddTable_MAdj("^!0|^18|^9|^9|^9|^9|^9|^9|^9|^9|^!10;", strprint, pcol(), "")
                    Call .TableCell(True, tcFontBold, 1, 3)
                    Call .TableCell(True, tcFontBold, 1, 5)
                    Call .TableCell(True, tcFontBold, 1, 6)
                    Call .TableCell(True, tcFontBold, 1, 8)
                    .EndTable
                    
                    .StartTable
                    strprint = "||(บาท)|(บาท)|(บาท)|(บาท)|(บาท)|(บาท)|||"
                    Call .AddTable_MAdj("^!0|^18|^9|^9|^9|^9|^9|^9|^9|^9|^!10;", strprint, pcol(), "")
                    Call .TableCell(True, tcFontBold, 1, 5)
                    Call .TableCell(True, tcFontBold, 1, 8)
                    .EndTable
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
                 
                    .TableBorder = tbAll
                    
                    strprint = "|การบริหารจัดการเครื่องจักรกล|" & Format_Money(mCArray_Detail(1, col_det.PER_AMT)) & "|"
                                tmpNum = val(mCArray(1, COL.EST_PER_EXP)) - val(mCArray_Detail(1, col_det.PER_AMT))
                                
                                strprint = strprint & Format_Money(str(tmpNum)) & "|"
                    strprint = strprint & Format_Money(mCArray(1, COL.EST_PER_EXP)) & "|" & _
                                Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH)))) & "|"
                                tmpNum = val(mCArray(1, COL.EST_OPR_EXP)) - SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH)))
                                
                                strprint = strprint & Format_Money(str(tmpNum)) & "|"
                    strprint = strprint & Format_Money(mCArray(1, COL.EST_OPR_EXP)) & "|" & _
                                Format_Money(mCArray(1, COL.EST_INV_EXP)) & "|" & _
                                "-|" & Format_Money(val(mCArray(1, COL.EST_PER_EXP)) + val(mCArray(1, COL.EST_OPR_EXP)))
                    Call .AddTable_MAdj("^!0|<18|>9|>9|>9|>9|>9|>9|>9|>9|>!10;", strprint, pcol(), "")
                                  
                    .FontBold = True
                    strprint = "|รวมประมาณการตามงบรายจ่าย|" & Format_Money(mCArray_Detail(1, col_det.PER_AMT)) & "|"
                                tmpNum = val(mCArray(1, COL.EST_PER_EXP)) - val(mCArray_Detail(1, col_det.PER_AMT))
                                
                                strprint = strprint & Format_Money(str(tmpNum)) & "|"
                    strprint = strprint & Format_Money(mCArray(1, COL.EST_PER_EXP)) & "|" & _
                                Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH)))) & "|"
                                tmpNum = val(mCArray(1, COL.EST_OPR_EXP)) - SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH)))
                                
                                strprint = strprint & Format_Money(str(tmpNum)) & "|"
                    strprint = strprint & Format_Money(mCArray(1, COL.EST_OPR_EXP)) & "|" & _
                                Format_Money(val(mCArray(1, COL.EST_INV_EXP)) + val(mCArray(1, COL.EST_OTH_INV_EXP))) & "|" & _
                                Format_Money(mCArray(1, COL.EST_OTH_EXP)) & "|" & Format_Money(val(mCArray(1, COL.EST_PER_EXP)) + val(mCArray(1, COL.EST_OPR_EXP)))
                    Call .AddTable_MAdj("^!0|^18|>9|>9|>9|>9|>9|>9|>9|>9|>!10;", strprint, pcol(), "")
                    
                    strprint = "|รวมประมาณการต้นทุนผลผลิต|||||||||" & Format_Money(val(mCArray(1, COL.EST_PER_EXP)) + val(mCArray(1, COL.EST_OPR_EXP)))
                    Call .AddTable_MAdj("^!0|>90|^0|^0|^0|^0|^0|^0|^0|^0|>!10;", strprint, pcol(), "")

                    Call .DrawLine(.currentX - 80, .currentY - 30, .currentX + 1460, .currentY - 30)
                    
                    strprint = "|ปริมาณผลผลิต|||||||||" & Format_Money(val(mCArray(1, COL.EST_INCOME)) / 1000)
                    Call .AddTable_MAdj("^!0|>90|^0|^0|^0|^0|^0|^0|^0|^0|>!10;", strprint, pcol(), "")
                    strprint = "|หน่วยนับ|||||||||บาท /วันมาตรฐาน"
                    Call .AddTable_MAdj("^!0|>90|^0|^0|^0|^0|^0|^0|^0|^0|>!10;", strprint, pcol(), "")
                    
                    dblTmp1 = val(mCArray(1, COL.EST_PER_EXP)) + val(mCArray(1, COL.EST_OPR_EXP))
                    dblTmp2 = val(mCArray(1, COL.EST_INCOME)) / 1000
                    If dblTmp2 = 0 Then
                        dblTmp3 = 0
                    Else
                        dblTmp3 = dblTmp1 / dblTmp2
                    End If
                    
                    strprint = "|ต้นทุนผลิต/หน่วย|||||||||" & Format_Money(str(dblTmp3))
                    Call .AddTable_MAdj("^!0|>90|^0|^0|^0|^0|^0|^0|^0|^0|>!10;", strprint, pcol(), "")
                    .FontBold = False
                    
                  If mCArray(1, COL.EST_REMARK) <> "" Then
                     .TableBorder = tbNone
                     .FontUnderline = True
                     .FreeLine
                     dblTmp3 = .currentY
                     strprint = "หมายเหตุ|;"
                     Call .AddTable_MAdj("<5|<95;", strprint, pcol(), "")
                     .FontUnderline = False
                     .currentY = dblTmp3
                     strprint = "|เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง ในปีงบประมาณ พ.ศ. " & mParam("BUDGET_YEAR") & " มีนโยบายดังนี้;"
                     Call .AddTable_MAdj("<5|<95;", strprint, pcol(), "")
'                     strprint = "|งบบุคลากร ลดค่าจ้างลูกจ้างชั่วคราว จำนวน 2 อัตรา และปรับเพิ่มเป็นพนักงานเงินทุน 2 อัตรา"
                     strprint = "|" & mCArray(1, COL.EST_REMARK) & ";"
                     Call .AddTable_MAdj("<7|<93;", strprint, pcol(), "")
                  End If
           ' END ================================================
           
 '/////////////////////////////////////////////////////////////////////////////////////////////
            Case "ALL"
                    ' Table 1 ================================================
                    
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    Asum = .currentY
                    strprint = "ตารางที่ 1|"
                    Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                    .currentY = Asum
                    .FontUnderline = False
                    strprint = "|ระบุผลผลิต /หน่วยนับ /ประมาณ /กิจกรรม|"
                    Call .AddTable_MAdj("<7|<92|;", strprint, pcol(), "")
                    .FontBold = False
 
                    .TableBorder = tbAll
                    strprint = "ชื่อผลผลิต|หน่วยนับ|ปริมาณ|กิจกรรม"
                    Call .AddTable_MAdj("^30|^15|^25|^30;", strprint, pcol(), "")
           
                    For i = 1 To mCArray.ItemCount
                        strprint = "การให้เช่าเครื่องจักรกล|วันมาตรฐาน|" & Format_Money(val(mCArray(i, COL.EST_INCOME)) / 1000) & "|การบริหารจัดการเครื่องจักรกล"
                        Call .AddTable_MAdj("<30|^15|>25|<30;", strprint, pcol(), "")
                    Next i
        
                   .FreeLine

                   ' Table 2 ================================================
                   
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    Asum = .currentY
                    strprint = "ตารางที่ 2|"
                    Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                    .currentY = Asum
                    .FontUnderline = False
                    strprint = "|กำหนดหน่วยงานหลัก /หน่วยงานสนับสนุน|"
                    Call .AddTable_MAdj("<7|<93|;", strprint, pcol(), "")
                    .FontBold = False
                    
                     .TableBorder = tbAll
                    strprint = "หน่วยงานหลัก|หน่วยงานสนับสนุน"
                    Call .AddTable_MAdj("^50|^50;", strprint, pcol(), "")
                    
                    For i = 1 To mCArray_Detail2.ItemCount
                        strprint = mCArray_Detail2(i, col_det2.MAIN_ORG) & "|"
                        Call .AddTable_MAdj("<50|<50;", strprint, pcol(), "")
                    Next i
                        
           
                    ' Table 3 ================================================
                    .NewPage
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    Asum = .currentY
                    strprint = "ตารางที่ 3|"
                    Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                    .currentY = Asum
                    .FontUnderline = False
                    strprint = "|ข้อมูลค่าใช้จ่าย (จากงบการเงิน) ของปีงบประมาณ พ.ศ. " & mParam("BUDGET_YEAR") - 2 & " (ย้อนหลัง 2 ปี ก่อนปีที่ขอ) จำแนกตามงบรายจ่าย|"
                    Call .AddTable_MAdj("<7|<93|;", strprint, pcol(), "")
                    .FontBold = False
                    
                    .TableBorder = tbAll
                    .StartTable
                    strprint = "|งบบุคลากร|งบดำเนินงาน||งบลงทุน|รวมทั้งสิ้น"
                    Call .AddTable_MAdj("^!0|^20|^20|^20|^20|^!20;", strprint, pcol(), "")
                    Call .TableCell(2, tcRowSpan, 1, 2, 1, 2)
                    Call .TableCell(2, tcRowSpan, 1, 5, 1, 5)
                    Call .TableCell(2, tcRowSpan, 1, 6, 1, 6)
                    Call .TableCell(2, tcColSpan, 1, 3, 1, 3)
                    Call .TableCell(7, tcAlign, 1, 2)
                    Call .TableCell(7, tcAlign, 1, 5)
                    Call .TableCell(7, tcAlign, 1, 6)
                    strprint = "||ค่าใช้จ่ายเงินสด|ไม่เป็นเงินสด||"
                    Call .AddTable_MAdj("^!0|^20|^20|^20|^20|^!20;", strprint, pcol(), "")
                    .EndTable
                    
                    .TableBorder = tbAll
                    
                    For i = 1 To mCArray_Detail.ItemCount
                        strprint = "|" & Format_Money(mCArray_Detail(i, col_det.PER_AMT)) & "|" & _
                                Format_Money(mCArray_Detail(i, col_det.OPR_AMT_CASH)) & "|" & _
                                Format_Money(mCArray_Detail(i, col_det.OPR_AMT_NON_CASH)) & "|" & _
                                Format_Money(mCArray_Detail(i, col_det.INV_AMT)) & "|" & _
                                 Format_Money(val(mCArray_Detail(i, col_det.PER_AMT)) + val(mCArray_Detail(i, col_det.OPR_AMT_CASH)) + val(mCArray_Detail(i, col_det.OPR_AMT_NON_CASH)) + val(mCArray_Detail(i, col_det.INV_AMT)))
                        Call .AddTable_MAdj("^!0|>20|>20|>20|>20|>!20;", strprint, pcol(), "")
                    Next i
                    .FreeLine
                    
                     .TableBorder = tbNone
                     strprint = "กรณีตัวอย่าง|"
                     Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                     strprint = "1. ในกรณีนี้จัดทำคำขอประมาณการรายจ่ายประจำปีงบประมาณ พ.ศ. " & _
                                    mParam("BUDGET_YEAR") & " ให้ใช้ข้อมูลรายจ่ายจริงของ|"
                     Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                     strprint = "    ปีงบประมาณ พ.ศ. " & val(mParam("BUDGET_YEAR")) - 2 & " เป็นปีฐานในการคำนวณ|"
                     Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                     strprint = "2. ค่าใช้จ่ายที่ไม่เป็นเงินสด เช่น ค่าเสื่อมราคาสินทรัพย์ ขาดทุนจากการตัดบัญชีทรัพย์สินเนื่องจากทรัพย์สินสูญหาย|"
                     Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                     strprint = "3. งบลงทุน ให้แสดงค่าใช้จ่ายที่เกิดขึ้นจริงของปีงบประมาณที่นำมาคำนวณ|"
                     Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                     
                    ' Table 4 ================================================
                    .NewPage
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    Asum = .currentY
                    strprint = "ตารางที่ 4|"
                    Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                    .currentY = Asum
                    .FontUnderline = False
                    strprint = "|กระจายค่าใช้จ่ายเข้าหน่วยงานหลักและหน่วยงานสนับสนุน (ข้อมูลจากตารางที่ 3)|"
                    Call .AddTable_MAdj("<7|<93|;", strprint, pcol(), "")
                    .FontBold = False
                                        
                    strFormat = "^!0|^30|^10|^20|^10|^20;"
                    .TableBorder = tbAll
                    .StartTable
                    
                    strprint = "|หน่วยงาน|ค่าใช้จ่าย|||;"
                    Call .AddTable_MAdj(strFormat, strprint, pcol(), "")
                    strprint = "||งบบุคลากร||งบดำเนินงาน|;"
                    Call .AddTable_MAdj(strFormat, strprint, pcol(), "")
                    strprint = "||สัดส่วน" & vbCrLf & "(%)|จำนวนเงิน" & vbCrLf & "(บาท)|สัดส่วน" & vbCrLf & "(%)|จำนวนเงิน" & vbCrLf & "(บาท);"
                    Call .AddTable_MAdj(strFormat, strprint, pcol(), "")
                    
                    Call .TableCell(4, tcRowSpan, 1, 2, 4, 2)
                    Call .TableCell(taCenterMiddle, tcAlign, 1, 2)
                    Call .TableCell(4, tcColSpan, 1, 3, 1, 6)
                    Call .TableCell(taCenterMiddle, tcAlign, 1, 3)
                    Call .TableCell(2, tcColSpan, 2, 3, 2, 4)
                    Call .TableCell(taCenterMiddle, tcAlign, 2, 3)
                    Call .TableCell(2, tcColSpan, 2, 5, 2, 6)
                    Call .TableCell(taCenterMiddle, tcAlign, 2, 6)
                    
                    .EndTable
                    
                    .TableBorder = tbAll
                    tmpNum = 0
                    Asum = 0
                    Bsum = 0
                    Dsum = 0
                    Csum = 0
                    
                    For i = 1 To mCArray_Detail2.ItemCount

                        tmpNum = tmpNum + 1
                        If i = 1 Then
                            strprint = "|หน่วยงานหลัก|||||;"
                            .TableBorder = tbColumns
                            .FontBold = True
                            strFormat = "^!0|^30|>10|>20|>10|>20|^!0;"
                            dStartDrawY = .currentY
                            Call .AddTable_MAdj(strFormat, strprint, pcol(), "")
                            .FontBold = False
                        End If
                        strFormat = "^!0|<30|>10|>20|>10|>20;"
                        strprint = "|" & tmpNum & ". "
                        strprint = strprint & mCArray_Detail2(i, col_det2.MAIN_ORG) & "|" & _
                                Format_Money(mCArray_Detail2(i, col_det2.RATIO_PER)) & "|" & _
                                Format_Money(val(mCArray_Detail(1, col_det.PER_AMT)) * val(mCArray_Detail2(i, col_det2.RATIO_PER)) / 100) & "|" & _
                                Format_Money(mCArray_Detail2(i, col_det2.RATIO_OPR)) & "|" & _
                                Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100) & ";"
                        
                        Call .AddTable_MAdj(strFormat, strprint, pcol(), "")
                        .TableBorder = tbAll
                        Asum = Asum + val(mCArray_Detail2(i, col_det2.RATIO_PER))
                        Bsum = Bsum + (val(mCArray_Detail(1, col_det.PER_AMT)) * val(mCArray_Detail2(i, col_det2.RATIO_PER)) / 100)
                        Csum = Csum + val(mCArray_Detail2(i, col_det2.RATIO_OPR))
                        Dsum = Dsum + (SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100)

                        If i = 1 Then
                           Call DrawLineVerticalSpecial(mvsp, pcol(), strFormat, 7, dStartDrawY, .currentY)
                        End If
                    Next i
                    
                    Call .AddTable_MAdj(strFormat, "|||||;", pcol(), "")
                    .FontBold = True
                    strprint = "|รวมค่าใช้จ่ายทั้งสิ้น|" & _
                         Format_Money(str(Asum)) & "|" & Format_Money(str(Bsum)) & "|" & _
                         Format_Money(str(Csum)) & "|" & Format_Money(str(Dsum)) & ";"
                    strFormat = "^!0|^30|>10|>20|>10|>20;"
                    Call .AddTable_MAdj(strFormat, strprint, pcol(), "")
                    .FontBold = False

                     .TableBorder = tbNone
                     .FontUnderline = True
                     .FreeLine
                     dblTmp3 = .currentY
                     strprint = "หมายเหตุ|"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
                     .currentY = dblTmp3
                     .FontUnderline = False
                     strprint = "|1. คำนวณค่าใช้จ่ายเฉพาะงบบุคลากร และงบดำเนินงาน (เฉพาะส่วนที่เป็นค่าใช้จ่ายเงินสด) ไม่รวมงบลงทุน"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
                     strprint = "|    และงบรายจ่ายอื่น"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
                     strprint = "|2. การกำหนดสัดส่วน (%) ค่าใช้จ่ายเข้าหน่วยงานหลักและหน่วยงานสนับสนุนตามสัดส่วนภาระงาน"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
                     strprint = "|    ผลรวมของสัดส่วนค่าใช้จ่ายจะเท่ากับ 100% ของแต่ละงบรายจ่าย"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
          
                    ' Table 5 ================================================
                    .NewPage
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    Asum = .currentY
                    strprint = "ตารางที่ 5|"
                    Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                    .currentY = Asum
                    .FontUnderline = False
                    strprint = "|แสดงการกระจายต้นทุนของหน่วยงานสนับสนุนเข้าหน่วยงานหลักตามสัดส่วนภาระงาน (%) (ข้อมูลจากตารางที่ 4)|"
                    Call .AddTable_MAdj("<7|<93|;", strprint, pcol(), "")
                    .FontBold = False
                                        
                    Asum = 0
                    Bsum = 0
                    Dsum = 0
                    Csum = 0
                    
                    .TableBorder = tbColumns
                    
                    dStartDrawY = .currentY
                     .StartTable
                        Call .AddTable_MAdj("^!0|^40|^30|^!30;", "|หน่วยงานหลัก||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^40|^30|^!30;", "|||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^40|^15|^15|^15|^!15;", "|||||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^40|^15|^15|^15|^!15;", "|||||;", pcol(), "")
                        
                        Call .TableCell(4, tcRowSpan, 1, 2, 4, 2)
                        Call .TableCell(taCenterMiddle, tcAlign, 1, 2)
                     .EndTable
                     
                     .currentY = dStartDrawY
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
                    strprint = "||ต้นทุนของหน่วยงานหลัก|รวมต้นทุนของหน่วยงานหลัก"
                    Call .AddTable_MAdj("^!0|^40|^30|^!30;", strprint, pcol(), "")
                    Call .AddTable_MAdj("^!0|^40|^30|^!30;", "||(จากตารางที่ 4)|", pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^40|^30|^!30;", 3, 4)
                    strprint = "||งบบุคลากร|งบดำเนินงาน|งบบุคลากร|งบดำเนินงาน"
                    Call .AddTable_MAdj("^!0|^40|^15|^15|^15|^!15;", strprint, pcol(), "")
                    strprint = "||(บาท)|(บาท)|(บาท)|(บาท)"
                    Call .AddTable_MAdj("^!0|^40|^15|^15|^15|^!15;", strprint, pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
           
                    .TableBorder = tbAll
                    tmpNum = 0
                    For i = 1 To mCArray_Detail2.ItemCount
                        tmpNum = tmpNum + 1
                        strprint = "|" & tmpNum & ". "
                        strprint = strprint & mCArray_Detail2(i, col_det2.MAIN_ORG) & "|" & _
                                Format_Money(val(mCArray_Detail(1, col_det.PER_AMT)) * val(mCArray_Detail2(i, col_det2.RATIO_PER)) / 100) & "|" & _
                                Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100) & "|" & _
                                Format_Money(val(mCArray_Detail(1, col_det.PER_AMT)) * val(mCArray_Detail2(i, col_det2.RATIO_PER)) / 100) & "|" & _
                                Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100)
                        
                        Call .AddTable_MAdj("^!0|<40|>15|>15|>15|>!15;", strprint, pcol(), "")
                        Asum = Asum + (val(mCArray_Detail(1, col_det.PER_AMT)) * val(mCArray_Detail2(i, col_det2.RATIO_PER)) / 100)
                        Bsum = Bsum + (SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100)
                        Csum = Csum + (val(mCArray_Detail(1, col_det.PER_AMT)) * val(mCArray_Detail2(i, col_det2.RATIO_PER)) / 100)
                        Dsum = Dsum + (SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100)
                    Next i
           
                    Call .AddTable_MAdj("^!0|<40|>15|>15|>15|>!15;", "|||||", pcol(), "")
                    .FontBold = True
                    strprint = "|รวมทั้งสิ้น|" & _
                                    Format_Money(str(Asum)) & "|" & Format_Money(str(Bsum)) & "|" & _
                                    Format_Money(str(Csum)) & "|" & Format_Money(str(Dsum))
                    Call .AddTable_MAdj("^!0|^40|>15|>15|>15|>!15;", strprint, pcol(), "")
                    .FontBold = False
                    
                    .TableBorder = tbNone
                    .FontUnderline = True
                    .FreeLine
                    dblTmp3 = .currentY
                    
                     strprint = "หมายเหตุ|"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
                     .currentY = dblTmp3
                     .FontUnderline = False
                     strprint = "|กำหนดสัดส่วน (%) ค่าใช้จ่ายของหน่วยงานสนับสนุนเข้าหน่วยงานหลัก จากการให้บริการของหน่วยงานสนับสนุน"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
                     strprint = "|แก่หน่วยงานหลัก"
                     Call .AddTable_MAdj("<8|<92;", strprint, pcol(), "")
                    
                    ' Table 6 ================================================
                    .Orientation = orLandscape
                    .NewPage
                                                  
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    Asum = .currentY
                    strprint = "ตารางที่ 6|"
                    Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                    .currentY = Asum
                    .FontUnderline = False
                    strprint = "|แสดงการปันส่วนต้นทุนของหน่วยงานหลักหลังรับต้นทุนจากหน่วยสนับสนุนเข้าสู่กิจกรรม(ข้อมูลจากตารางที่ 5)|"
                    Call .AddTable_MAdj("<5|<95|;", strprint, pcol(), "")
                    .FontBold = False
                    
                    Asum = 0
                    Bsum = 0
                    Dsum = 0
                    Csum = 0
                    
                    .TableBorder = tbColumns
                    
                    dStartDrawY = .currentY
                     .StartTable
                        Call .AddTable_MAdj("^!0|^25|^25|^30|^!20;", "|หน่วยงานหลัก|||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^25|^25|^30|^!20;", "||||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^25|^25|^30|^!20;", "||||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^25|^12|^13|^15|^15|^10|^!10;", "|||||||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^25|^12|^13|^5|^10|^5|^10|^10|^!10;", "|||||||||;", pcol(), "")
                        Call .AddTable_MAdj("^!0|^25|^12|^13|^5|^10|^5|^10|^10|^!10;", "|||||||||;", pcol(), "")
                        
                        Call .TableCell(6, tcRowSpan, 1, 2, 6, 2)
                        Call .TableCell(taCenterMiddle, tcAlign, 1, 2)
                     .EndTable
                     
                     .currentY = dStartDrawY
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
                    strprint = "||ต้นทุนของหน่วยงานหลัก|กิจกรรมที่ 1|รวมต้นทุน"
                    Call .AddTable_MAdj("^!0|^25|^25|^30|^!20;", strprint, pcol(), "")
                    strprint = "||หลังรับต้นทุนจากหน่วยงานสนับสนุน|ชื่อ  การบริหารจัดการเครื่องจักรกล|หน่วยงาน"
                    Call .AddTable_MAdj("^!0|^25|^25|^30|^!20;", strprint, pcol(), "")
                    Call .AddTable_MAdj("^!0|^25|^25|^30|^!20;", "||(จากตารางที่ 5)||", pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^25|^25|^30|^!20;", 3, 5)
                    strprint = "||งบบุคลากร|งบดำเนินงาน|งบบุคลากร|งบดำเนินงาน|งบบุคลากร|งบดำเนินงาน"
                    Call .AddTable_MAdj("^!0|^25|^12|^13|^15|^15|^10|^!10;", strprint, pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^25|^12|^13|^5|^10|^5|^10|^10|^!10;", 5, 8)
                    strprint = "||(บาท)|(บาท)|สัดส่วน|จำนวนเงิน|สัดส่วน|จำนวนเงิน|(บาท)|(บาท)"
                    Call .AddTable_MAdj("^!0|^25|^12|^13|^5|^10|^5|^10|^10|^!10;", strprint, pcol(), "")
                    strprint = "||||%|(บาท)|%|(บาท)||"
                    Call .AddTable_MAdj("^!0|^25|^12|^13|^5|^10|^5|^10|^10|^!10;", strprint, pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
                    
                    .TableBorder = tbAll
                    tmpNum = 0
                    For i = 1 To mCArray_Detail2.ItemCount
                        tmpNum = tmpNum + 1
                        strprint = "|" & tmpNum & ". "
                        strprint = strprint & mCArray_Detail2(i, col_det2.MAIN_ORG) & "|" & _
                        Format_Money(val(mCArray_Detail2(i, col_det2.RATIO_PER)) * val(mCArray_Detail(1, col_det.PER_AMT)) / 100) & "|" & _
                        Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100) & "|" & _
                        Format_Money(val(mCArray_Detail2(i, col_det2.RATIO_PER))) & "|" & _
                        Format_Money(val(mCArray_Detail2(i, col_det2.RATIO_PER)) * val(mCArray_Detail(1, col_det.PER_AMT)) / 100) & "|" & _
                        Format_Money(val(mCArray_Detail2(i, col_det2.RATIO_OPR))) & "|" & _
                        Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100) & "|" & _
                        Format_Money(val(mCArray_Detail2(i, col_det2.RATIO_PER)) * val(mCArray_Detail(1, col_det.PER_AMT)) / 100) & "|" & _
                        Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100)
                        
                        Asum = Asum + (val(mCArray_Detail2(i, col_det2.RATIO_PER)) * val(mCArray_Detail(1, col_det.PER_AMT)) / 100)
                        Bsum = Bsum + (SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))) * val(mCArray_Detail2(i, col_det2.RATIO_OPR)) / 100)
                        Call .AddTable_MAdj("^!0|<25|>12|>13|>5|>10|>5|>10|>10|>!10;", strprint, pcol(), "")
                    Next i
           
                    Call .AddTable_MAdj("^!0|^25|>12|>13|>5|>10|>5|>10|>10|>!10;", "|||||||||", pcol(), "")
                     
                     .FontBold = True
                    strprint = "|รวมต้นทุนกิจกรรม|" & _
                                    Format_Money(str(Asum)) & "|" & Format_Money(str(Bsum)) & "|" & _
                                    "|" & Format_Money(str(Asum)) & "|" & "|" & Format_Money(str(Bsum)) & "|" & _
                                    Format_Money(str(Asum)) & "|" & Format_Money(str(Bsum))
                    Call .AddTable_MAdj("^!0|^25|>12|>13|>5|>10|>5|>10|>10|>!10;", strprint, pcol(), "")
                     
                     .FontBold = False
           
           

          
                    ' Table 7 ================================================
                    .Orientation = orPortrait
                    .NewPage
                                                   
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    Asum = .currentY
                    strprint = "ตารางที่ 7|"
                    Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                    .currentY = Asum
                    .FontUnderline = False
                    strprint = "|แสดงการเชื่อมโยงต้นทุนกิจกรรมเข้าสู่ผลผลิต|"
                    Call .AddTable_MAdj("<7|<93|;", strprint, pcol(), "")
                    .FontBold = False
                    
                    Asum = 0
                    Bsum = 0
                    
                    .TableBorder = tbColumns
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
                    strprint = "||ต้นทุนกิจกรรม (จากตารางที่ 6)|"
                    Call .AddTable_MAdj("^!0|^40|^30|^!30;", strprint, pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^40|^30|^!30;", 3, 3)
                    strprint = "|ชื่อกิจกรรม|งบบุคลากร|งบดำเนินงาน|ต้นทุนผลผลิต"
                    Call .AddTable_MAdj("^!0|^40|^15|^15|^!30;", strprint, pcol(), "")
                    strprint = "||(บาท)|(บาท)|ชื่อการให้เช่าเครื่องจักรกล"
                    Call .AddTable_MAdj("^!0|^40|^15|^15|^!30;", strprint, pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
                 
                    .TableBorder = tbAll
                    strprint = "|การบริหารจัดการเครื่องจักรกล|" & Format_Money(mCArray_Detail(1, col_det.PER_AMT)) & _
                    "|" & Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH)))) & "|" & _
                    Format_Money(val(mCArray_Detail(1, col_det.PER_AMT)) + SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))))
                    Call .AddTable_MAdj("^!0|<40|>15|>15|>!30;", strprint, pcol(), "")
                    
                    Call .AddTable_MAdj("^!0|^40|>15|>15|>!30;", "||||-", pcol(), "")
                    
                    .FontBold = True
                    strprint = "|รวม|" & Format_Money(mCArray_Detail(1, col_det.PER_AMT)) & _
                    "|" & Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH)))) & "|" & _
                    Format_Money(val(mCArray_Detail(1, col_det.PER_AMT)) + SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))))
                    Call .AddTable_MAdj("^!0|^40|>15|>15|>!30;", strprint, pcol(), "")
                    
                    strprint = "|รวมต้นทุนผลผลิต (บาท / วันมาตรฐาน )|" & Format_Money(val(mCArray_Detail(1, col_det.PER_AMT)) + SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH))))
                    Call .AddTable_MAdj("^!0|>70|>!30;", strprint, pcol(), "")
                    strprint = "|ปริมาณผลผลิต (วันมาตรฐาน )|" & Format_Money(val(mCArray(1, COL.EST_INCOME)) / 1000)
                    Call .AddTable_MAdj("^!0|>70|>!30;", strprint, pcol(), "")
                    strprint = "|หน่วยนับ|บาท /วันมาตรฐาน"
                    Call .AddTable_MAdj("^!0|>70|>!30;", strprint, pcol(), "")
                    
                    dblTmp1 = val(mCArray_Detail(1, col_det.PER_AMT)) + SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH)))
                    dblTmp2 = val(mCArray(1, COL.EST_INCOME)) / 1000
                    If dblTmp2 = 0 Then
                        dblTmp3 = 0
                    Else
                        dblTmp3 = dblTmp1 / dblTmp2
                    End If
                  
                    strprint = "|ต้นทุนผลผลิต/หน่วย|" & Format_Money(str(dblTmp3))
                    Call .AddTable_MAdj("^!0|>70|>!30;", strprint, pcol(), "")
                    .FontBold = False
                    
                    .TableBorder = tbNone
                    .FreeLine
                    .FontUnderline = True
                    strprint = "หมายเหตุ|"
                     Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                     dblTmp3 = .currentY
                     .FontUnderline = False
                     strprint = "|ต้นทุนผลผลิต/หน่วย|=||;"
                     Call .AddTable_MAdj("<8|<15|^7|>14|<56;", strprint, pcol(), "")
                     .currentY = dblTmp3
                     .FontUnderline = True
                     strprint = "|||รวมต้นทุนผลผลิต|;"
                     Call .AddTable_MAdj("<8|<15|^7|>14|<56;", strprint, pcol(), "")
                     .FontUnderline = False
                     strprint = "|||ปริมาณผลผลิต|;"
                     Call .AddTable_MAdj("<8|<15|^7|>14|<56;", strprint, pcol(), "")
           
                    ' Table 8 ================================================
                    .Orientation = orLandscape
                    .NewPage
                    
                    .TableBorder = tbNone
                    .FontBold = True
                    .FontUnderline = True
                    Asum = .currentY
                    strprint = "ตารางที่ 8|"
                    Call .AddTable_MAdj("<100|;", strprint, pcol(), "")
                    .currentY = Asum
                    .FontUnderline = False
                    strprint = "|การแสดงยอดรวมประมาณต้นทุนผลผลิต เพื่อใช้กรอกแบบฟอร์มคำขอประมาณการรายจ่ายประจำปีงบประมาณ พ.ศ. " & mParam("BUDGET_YEAR") & " (ปีที่ขออนุมัติ)|"
                    Call .AddTable_MAdj("<5|<95|;", strprint, pcol(), "")
                    .FontBold = False
                    
                    .TableBorder = tbColumns
                    
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
                    strprint = "||ประมาณต้นทุนกิจกรรม|"
                    Call .AddTable_MAdj("^!0|^18|^72|^!10;", strprint, pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^18|^72|^!10;", 3, 3)
                    strprint = "||งบบุคลากร|งบดำเนินงาน|||"
                    Call .AddTable_MAdj("^!0|^18|^27|^27|^9|^9|^!10;", strprint, pcol(), "")
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^18|^27|^27|^9|^9|^!10;", 3, 4)
                    strprint = "|ชื่อกิจกรรม|วงเงินจาก|ปรับเพิ่ม/|รวมคำขอ|วงเงินจาก|ปรับเพิ่ม/|รวมคำขอ|งบลงทุน|งบรายจ่ายอื่น|ต้นทุนผลผลิตที่ 1"
                    .StartTable
                    Call .AddTable_MAdj("^!0|^18|^9|^9|^9|^9|^9|^9|^9|^9|^!10;", strprint, pcol(), "")
                    Call .TableCell(True, tcFontBold, 1, 3)
                    Call .TableCell(True, tcFontBold, 1, 5)
                    Call .TableCell(True, tcFontBold, 1, 6)
                    Call .TableCell(True, tcFontBold, 1, 8)
                    Call .TableCell(True, tcFontBold, 1, 11)
                    .EndTable
                    
                    .StartTable
                    strprint = "||ตารางที่ 7|(ลด)|ประมาณการ|ตารางที่ 7|(ลด)|ประมาณการ|(บาท)|(บาท)|"
                    Call .AddTable_MAdj("^!0|^18|^9|^9|^9|^9|^9|^9|^9|^9|^!10;", strprint, pcol(), "")
                    Call .TableCell(True, tcFontBold, 1, 3)
                    Call .TableCell(True, tcFontBold, 1, 5)
                    Call .TableCell(True, tcFontBold, 1, 6)
                    Call .TableCell(True, tcFontBold, 1, 8)
                    .EndTable
                    
                    .StartTable
                    strprint = "||(บาท)|(บาท)|(บาท)|(บาท)|(บาท)|(บาท)|||"
                    Call .AddTable_MAdj("^!0|^18|^9|^9|^9|^9|^9|^9|^9|^9|^!10;", strprint, pcol(), "")
                    Call .TableCell(True, tcFontBold, 1, 5)
                    Call .TableCell(True, tcFontBold, 1, 8)
                    .EndTable
                    Call DrawLineHorizonSpecial(mvsp, pcol(), "^!0|^20|^40|^20|^!20;", 1, 5)
                 
                    .TableBorder = tbAll
                    
                    strprint = "|การบริหารจัดการเครื่องจักรกล|" & Format_Money(mCArray_Detail(1, col_det.PER_AMT)) & "|"
                                tmpNum = val(mCArray(1, COL.EST_PER_EXP)) - val(mCArray_Detail(1, col_det.PER_AMT))
                                
                                strprint = strprint & Format_Money(str(tmpNum)) & "|"
                    strprint = strprint & Format_Money(mCArray(1, COL.EST_PER_EXP)) & "|" & _
                                Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH)))) & "|"
                                tmpNum = val(mCArray(1, COL.EST_OPR_EXP)) - SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH)))
                                
                                strprint = strprint & Format_Money(str(tmpNum)) & "|"
                    strprint = strprint & Format_Money(mCArray(1, COL.EST_OPR_EXP)) & "|" & _
                                Format_Money(mCArray(1, COL.EST_INV_EXP)) & "|" & _
                                "-|" & Format_Money(val(mCArray(1, COL.EST_PER_EXP)) + val(mCArray(1, COL.EST_OPR_EXP)))
                    Call .AddTable_MAdj("^!0|<18|>9|>9|>9|>9|>9|>9|>9|>9|>!10;", strprint, pcol(), "")
                                  
                    .FontBold = True
                    strprint = "|รวมประมาณการตามงบรายจ่าย|" & Format_Money(mCArray_Detail(1, col_det.PER_AMT)) & "|"
                                tmpNum = val(mCArray(1, COL.EST_PER_EXP)) - val(mCArray_Detail(1, col_det.PER_AMT))
                                
                                strprint = strprint & Format_Money(str(tmpNum)) & "|"
                    strprint = strprint & Format_Money(mCArray(1, COL.EST_PER_EXP)) & "|" & _
                                Format_Money(SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH)))) & "|"
                                tmpNum = val(mCArray(1, COL.EST_OPR_EXP)) - SumOperCashNonCash(val(mCArray_Detail(1, col_det.OPR_AMT_CASH)), val(mCArray_Detail(1, col_det.OPR_AMT_NON_CASH)))
                                
                                strprint = strprint & Format_Money(str(tmpNum)) & "|"
                    strprint = strprint & Format_Money(mCArray(1, COL.EST_OPR_EXP)) & "|" & _
                                Format_Money(mCArray(1, COL.EST_INV_EXP)) & "|" & _
                                "-|" & Format_Money(val(mCArray(1, COL.EST_PER_EXP)) + val(mCArray(1, COL.EST_OPR_EXP)))
                    Call .AddTable_MAdj("^!0|^18|>9|>9|>9|>9|>9|>9|>9|>9|>!10;", strprint, pcol(), "")
                    
                    strprint = "|รวมประมาณการต้นทุนผลผลิต|" & Format_Money(val(mCArray(1, COL.EST_PER_EXP)) + val(mCArray(1, COL.EST_OPR_EXP)))
                    Call .AddTable_MAdj("^!0|>90|>!10;", strprint, pcol(), "")

                    Call .DrawLine(.currentX - 80, .currentY - 30, .currentX + 1460, .currentY - 30)
                    
                    strprint = "|ปริมาณผลผลิต|" & Format_Money(val(mCArray(1, COL.EST_INCOME)) / 1000)
                    Call .AddTable_MAdj("^!0|>90|>!10;", strprint, pcol(), "")
                    strprint = "|หน่วยนับ|บาท /วันมาตรฐาน"
                    Call .AddTable_MAdj("^!0|>90|>!10;", strprint, pcol(), "")
                    
                    dblTmp1 = val(mCArray(1, COL.EST_PER_EXP)) + val(mCArray(1, COL.EST_OPR_EXP))
                    dblTmp2 = val(mCArray(1, COL.EST_INCOME)) / 1000
                    If dblTmp2 = 0 Then
                        dblTmp3 = 0
                    Else
                        dblTmp3 = dblTmp1 / dblTmp2
                    End If
                    
                    strprint = "|ต้นทุนผลิต/หน่วย|" & Format_Money(str(dblTmp3))
                    Call .AddTable_MAdj("^!0|>90|>!10;", strprint, pcol(), "")
                    .FontBold = False

                  If mCArray(1, COL.EST_REMARK) <> "" Then
                     .TableBorder = tbNone
                     .FontUnderline = True
                     .FreeLine
                     dblTmp3 = .currentY
                     strprint = "หมายเหตุ|;"
                     Call .AddTable_MAdj("<5|<95;", strprint, pcol(), "")
                     .FontUnderline = False
                     .currentY = dblTmp3
                     strprint = "|เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง ในปีงบประมาณ พ.ศ. " & mParam("BUDGET_YEAR") & " มีนโยบายดังนี้;"
                     Call .AddTable_MAdj("<5|<95;", strprint, pcol(), "")
'                     strprint = "|งบบุคลากร ลดค่าจ้างลูกจ้างชั่วคราว จำนวน 2 อัตรา และปรับเพิ่มเป็นพนักงานเงินทุน 2 อัตรา"
                     strprint = "|" & mCArray(1, COL.EST_REMARK) & ";"
                     Call .AddTable_MAdj("<7|<93;", strprint, pcol(), "")
                  End If

                    ' END ================================================
         End Select
           
           
           
      .EndDoc
   'Call PrintOverlayPageNo(mvsp)
      
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub


Private Sub mvsp_EndPage()
    Dim tmpstr As String
    tmpstr = "ACCR" & mParam("SERVICE")
   'Call PrintFooterGlobal(mvsp, tmpStr)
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
   
   With mvsp
   
      If .CurrentPage <> 1 Then
         .CancelPrintFile = True
      End If
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
   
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


Dim pcol() As Long
Dim tbdTemp As TableBorderSettings
Dim strprint  As String
Dim sTableHead As String

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   
   
'      strprint = "รหัสหน่วยงาน|หน่วยงาน|งบบุคลากร|งบดำเนินงาน|รวม"
'   Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
   
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function SumOperCashNonCash(ByVal pOperCash As Double, ByVal pOperNonCash As Double, Optional ByVal pOperCashOnly As Boolean = True) As Double
On Error GoTo ErrHandle
   If pOperCashOnly Then
      SumOperCashNonCash = pOperCash
   Else
      SumOperCashNonCash = pOperCash + pOperNonCash
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumOperCashNonCash")
   Err.Raise gErrhandler.LastErrNo, "SumOperCashNonCash", gErrhandler.LastErrMsg
End Function
