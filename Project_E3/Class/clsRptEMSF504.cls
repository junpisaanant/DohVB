VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF504"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSF504"
Private Const SCREEN_ID As String = "EMSF504"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private mCArray As CGrdArray
Private mCArrayAllDetail As CGrdArray
Private total_part_expense_result As Double
Private total_part_expense_plan As Double
Private total_repair_expense_result As Double
Private total_repair_expense_plan As Double
Private mGridIndex As Long
Private Const CONST_ADJ_Y = 100
Private Const High2LineFont10 = 544    'ได้จากการคำนวน
Private Const HighPrintTotal = 1808    'ได้จากการคำนวน

Private Type TypeSystem
   System_Code As String
   System_Plan As String
   System_Result As String
End Type
Private yCurrent As Long
Private mAllSystem() As TypeSystem

Private Const CONST_FONT_THIS_BODY = 14

Private Const CONST_FORMAT_HEADER_TABLE = "^79|^21" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE_2 = "^79|^7|^7|^7" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE = "^18|^43|^38|^25|^26|^21|^20|^20|^15|^15|^15|^15|^15|^15|^15|^15|^15|^15|^15|^15|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^26|^33|^33|^21" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "^18|^43|<38|^25|^26|^21|^20|^20|^15|^15|^15|^15|^15|^15|^15|^15|^15|^15|^15|^15|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^26|>33|>33|^21" & VSP_NEW_LINE
'Private Const CONST_FORMAT_DETAIL = "^25|^40|^51|^26|^25|^27|^20|^15|^15|^15|^15|^15|^15|^15|^15|^15|^15|^15|^15|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^25|>38|>38;"
Private Const CONST_FORMAT_TOTAL = "^910|^614|>772|>772|^492" & VSP_NEW_LINE
'Private Const CONST_FORMAT_COMMIT = "^19|^25|^1|^25|^30|;"
Private Const CONST_FORMAT_COMMITEE = "^16|>5|^15|<7|^0|>5|^15|<10|^23" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 35
Private Const CONST_DOH_NO = 0                        '[n]  หมายเลขเครื่องจักรกล
Private Const CONST_DOH_NAME = 1                      '[n]   ชื่อเครื่องจักรกล
Private Const CONST_EQ_MAKE_NAME_MODEL_NAME = 2       '[n]   ยี่ห้อ / '[n]  รุ่น
Private Const CONST_OWNER_ORG_CODE_SCODE = 3          '[n] สังกัดหน่วยงาน
Private Const CONST_ORG_CODE_SCODE_REPAIR = 4         '[n]   รหัส ของหน่วยงานที่ซ่อม Y: ต้นสังกัดซ่อมN: หน่วยงานอื่นซ่อม
Private Const CONST_PLAN_ACTUAL_NAME = 5              '[n]   แผน/ผล
Private Const CONST_METER = 6                         '[n] มิเตอร์
Private Const CONST_EXCEED_NAME = 7                   '[n]   เกิน อายุที่ VB ถ้า EXCEED[i] > 0 ให้แสดง เกิน
Private Const CONST_EQ_ORDER = 8          '[n]   ความสำคัญในการซ่อมใหญ่
Private Const CONST_MONTH10 = 9           '[n] เดือนที่คาดว่าจะซ่อม เดือน 10Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH11 = 10          '[n] เดือนที่คาดว่าจะซ่อม เดือน 11Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH12 = 11          '[n] เดือนที่คาดว่าจะซ่อม เดือน 12Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH1 = 12           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 1Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH2 = 13           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 2Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH3 = 14           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 3Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH4 = 15           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 4Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH5 = 16           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 5Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH6 = 17           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 6Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH7 = 18           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 7Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH8 = 19           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 8Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH9 = 20           '[n]  เดือนที่คาดว่าจะซ่อม เดือน 9Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_TOTAL = 21                        'ประมาณค่าจ่างซ่อม + ประมาณค่าอะไหล่
Private Const CONST_EFFORT = 22           '[n]  เวลาทำการ (คน / วัน)
Private Const CONST_EST_REPAIR_EXPENSE = 23  '[n]  ประมาณค่าจ่างซ่อม
Private Const CONST_EST_PART_EXPENSE = 24    '[n] ประมาณค่าอะไหล่
Private Const CONST_DOH_ID = 25            '[n]  ID ของ เครื่องจักรกล
Private Const CONST_MAJOR_ID = 26          '[n]   ID ของ MAJOR_ID
Private Const CONST_FLAG_YEARLY = 27       '[n]   Flag ประจำปีY: ประจำปีN: ระหว่างปี
Private Const CONST_OWNER_ORG_ID = 28      '[n]  สังกัดหน่วยงาน(ID)
Private Const CONST_EXCEED = 29       '[n]  เกิน อายุที่ VB ถ้า EXCEED[I] > 0 แสดง "เกิน"
Private Const CONST_FLAG_OWNER_REPAIR = 30   '[n]  Y: ต้นสังกัดซ่อมN: หน่วยงานอื่นซ่อม
Private Const CONST_ORG_ID_REPAIR = 31     '[n]   ID ของหน่วยงานที่ซ่อม
Private Const CONST_PLAN_ACTUAL = 32      '[n]   แผน/ผล
Private Const CONST_STANDARD = 33  'อายุมาตราฐาน
Private Const CONST_PERCENT = 34  '%ความก้าวหน้า
'######################    Plan Detail ##################################
Private Const CONST_COL_COUNT_D = 6
Private Const CONST_EQ_SYSTEM_CODE_D = 0  'ระบบ
Private Const CONST_PLAN_NAME_D = 1 'แผน
Private Const CONST_ACTUAL_NAME_D = 2 'ผล
Private Const CONST_PLAN_ACTUAL_D = 3 'แผน/ผล
Private Const CONST_DOH_NO_D = 4
Private Const CONST_MAJOR_ID_D = 5
Private mLock As clsLockUI


Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set mPara = New Collection
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub
Private Sub Class_Terminate()
On Error GoTo ErrHandle

If Not mPara Is Nothing Then Set mPara = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle
    Call mPara.Add(Item, Key)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Property Set clsReport_CGridArray(RHS As CGrdArray)
On Error GoTo ErrHandle
  If mGridIndex = 0 Then
    Set mCArray = RHS
    Call mCArray.init(CONST_COL_COUNT)
  ElseIf mGridIndex = 1 Then
    Set mCArrayAllDetail = RHS
    Call mCArrayAllDetail.init(CONST_COL_COUNT_D)
  End If
  
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_CGridArray")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
On Error GoTo ErrHandle
      mGridIndex = RHS
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_clsReport_CGridArrayIndex")
   err.Raise gErrhandler.LastErrNo, "PropLet_clsReport_CGridArrayIndex", gErrhandler.LastErrMsg
End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle

Dim i As Long
For i = 1 To mPara.count
    mPara.Remove i
Next
Set mPara = Nothing
Set mPara = New Collection

BEFORE_EXIT:
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Public Function ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean

End Function

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
If mVSP Is Nothing Then GoTo BEFORE_EXIT
clsReport_Previews = Preview_Report(errcode)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean

End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

Call PrintHeaderReport     'print หัวของ report
Call PrintHeaderTable      'print หัวของ table

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderReport()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption1 As String
Dim sCaption2 As String
Dim sCaption3 As String
Dim sCaption4 As String
Dim ORG_CODE_AND_NAME As String
Dim Org_Code As String
Dim ORG_NAME As String
Dim ORG_CODE_1 As String
Dim ORG_CODE_2 As String
Dim ORG_CODE_3 As String
Dim foundpos As Integer
Dim foundpos2 As Integer
Dim Y As Long
Dim TextTable As String
Dim strprint As String
Dim strFormat As String

If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ในเงินทุน
   sCaption1 = gBudgetEquipType.NonGov_Desc & "ค่าเครื่องจักรกล ของกรมทางหลวง"
Else
   sCaption1 = gBudgetEquipType.Gov_Desc & "ค่าเครื่องจักรกล ของกรมทางหลวง"
End If
   sCaption2 = "ผลซ่อมปรับปรุงสภาพเครื่องจักรและยานพาหนะ"     'ผลซ่อมปรับปรุงสภาพเครื่องจักรและยานพาหนะ
   sCaption3 = "ประจำปีงบประมาณ " & mPara("YEAR_REPORT") 'ประจำปีงบประมาณ..........
   ORG_CODE_1 = mID(mPara("ORG_CODE"), 1, 1)
   ORG_CODE_2 = mID(mPara("ORG_CODE"), 2, 1)
   ORG_CODE_3 = mID(mPara("ORG_CODE"), 3, 1)
   sCaption4 = "ดำเนินการโดย " & mPara("ORG_NAME")          'ดำเนินการโดย....................
   
   With mVSP
'*****************เก็บค่าเก่า********************
      blnFBold = .fontBold
      lngFSize = .fontSize
      tblBorder = .TableBorder
'************************************************

'***************** บรรทัด 1 ********************
      .FontName = G_FONTNAMETOP
      .fontBold = G_FONTBOLDTOP  'true
      .fontSize = G_FONTSIZETOP  '16
      .TableBorder = tbNone
      
      .StartTable
      strFormat = "<20|^60|>20" & VSP_NEW_LINE
      strprint = "|" & sCaption1 & "|แบบ S-4" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      .EndTable
      
      .fontBold = G_FONTBOLDTOP  'true
      .fontSize = G_FONTSIZETOP  '16
      
      .StartTable
      strFormat = "<20|^60|>20" & VSP_NEW_LINE
      strprint = "|" & sCaption2 & "|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      .EndTable
            
      .TextAlign = taLeftMiddle
      .fontSize = 14
      .TableBorder = tbAll

      Y = .currentY
      .StartTable
      Call .AddTable(CONST_FORMAT_HEADER_TABLE, " ", "ศูนย์เครื่องจักรกล|รหัส", mCol, , , , 4000, , True)
      .EndTable
      .currentY = Y
      .TableBorder = tbNone
      
      .StartTable
      Call .AddTable("<20|^60|>20" & VSP_NEW_LINE, "", "|" & sCaption3 & "|วันที่พิมพ์ " & mPara("DATE_TIME") & VSP_NEW_LINE, mCol, , , , , , True)
      Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 2)
      Call .TableCell(12, tcFontSize, 1, 3)
      Call .TableCell(False, tcFontBold, 1, 3)
      Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable

      Y = .currentY - 46
      .currentY = Y
      .TextAlign = taLeftMiddle
      .fontSize = 14
      .TableBorder = tbAll
      TextTable = mPara("ORG_NAME") & "|" & ORG_CODE_1 & "|" & ORG_CODE_2 & "|" & ORG_CODE_3
        
      Call .AddTable(CONST_FORMAT_HEADER_TABLE_2, " ", TextTable, mCol, , , , 4000, , True)
      
      .currentY = Y
      .TableBorder = tbNone
      .StartTable
      Call .AddTable("<20|^60|>20" & VSP_NEW_LINE, "", "|" & sCaption4 & "|สำเนาฉบับที่ ............" & VSP_NEW_LINE, mCol, , , , , , True)
      Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 2)
      Call .TableCell(12, tcFontSize, 1, 3)
      Call .TableCell(False, tcFontBold, 1, 3)
      Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable
      
'      .Currenty = Y
'      Call .AddTable("<20|^60|>20;", "", "||;", mCol, , , , , , True)
      
'      .Currenty = Y
'      .FontBold = G_FONTBOLDTOP  'true
'      .FontSize = G_FONTSIZETOP  '16
'      .TextAlign = taCenterTop
'      .Text = sCaption4
'
'      .FontBold = False
'      .FontSize = 12
'      .TextAlign = taRightMiddle
'      .Text = "สำเนาฉบับที่ ............" & vbCrLf
'
'      .TableBorder = tbNone
'      Call .AddTable(CONST_FORMAT_HEADER_TABLE_2, " ", "|||", mCol, , , , 4000, , True) 'เว้นบรรทัด
  
'*****************คืนค่าเก่า********************
      .fontBold = blnFBold
      .fontSize = lngFSize
      .TableBorder = tblBorder
'************************************************
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg

End Sub

Private Sub SetAllSystem()
On Error GoTo ErrHandle
Dim i As Long
'000|010|020|030|040|050|060|070|080|090|110|130
ReDim mAllSystem(11) As TypeSystem
mAllSystem(0).System_Code = "000"
mAllSystem(1).System_Code = "010"
mAllSystem(2).System_Code = "020"
mAllSystem(3).System_Code = "030"
mAllSystem(4).System_Code = "040"
mAllSystem(5).System_Code = "050"
mAllSystem(6).System_Code = "060"
mAllSystem(7).System_Code = "070"
mAllSystem(8).System_Code = "080"
mAllSystem(9).System_Code = "090"
mAllSystem(10).System_Code = "110"
mAllSystem(11).System_Code = "130"


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetAllSystem")
   err.Raise gErrhandler.LastErrNo, "SetAllSystem", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle

Dim lngFSize As Long
Dim blnFBold As Boolean
Dim tblBorder As TableBorderSettings
Dim sCaption As String, sSystem As String
Dim i As Long

   With mVSP
   
      For i = 0 To UBound(mAllSystem)
         sSystem = sSystem & mAllSystem(i).System_Code & "|"
      Next
   
'*****************เก็บค่าเก่า********************
      blnFBold = .fontBold
      lngFSize = .fontSize
      tblBorder = .TableBorder
'************************************************

      .FontName = G_FONTNAMEHEADER
      .fontSize = 12                   'edit ให้เป็น 12
      .fontBold = G_FONTBOLDHEADER
      .TableBorder = tbAll
      
      'sCaption = "ลำดับที่|หมายเลขเครื่องจักรกล|ยี่ห้อ-รุ่น|สังกัด|มิเตอร์|อายุมาตราฐาน|เกินอายุ|แผน/ผล|ระบบที่ซ่อม|เดือนที่เข้าซ่อม|เวลา ทำการคน/วัน|ประมาณราคาค่าซ่อม|% ความ ก้าว หน้า"
      'Dim sFormat As String
      'sFormat = "^18|^43|^38|^25|^26|^21|^20|^20|^180|^144|^26|^66|^21" & VSP_NEW_LINE
      'Call .StartTable
      'Call .AddTable(sFormat, "", sCaption, mCol, , , , , , True)
      'Call .EndTable

      sCaption = "ลำดับที่|หมายเลขเครื่องจักรกล|ยี่ห้อ-รุ่น|สังกัด||อายุมาตราฐาน|เกินอายุ|||||||||||||||||||||||||||||"
      Call .StartTable
      Call .AddTable(CONST_FORMAT_TABLE, "", sCaption, mCol, , , , , , True)
      Call .AddTable(CONST_FORMAT_TABLE, "", "||||||||" & sSystem & "10|11|12|1|2|3|4|5|6|7|8|9||ค่าจ้าง ซ่อม|ค่าอะไหล่|", mCol, , , , , False, True)
      Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
      Call .TableCell(2, tcRowSpan, 1, 2, 2, 2)
      Call .TableCell(2, tcRowSpan, 1, 3, 2, 3)
      Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
      Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)
      Call .TableCell(2, tcRowSpan, 1, 6, 2, 6)
      Call .TableCell(2, tcRowSpan, 1, 7, 2, 7)
      Call .TableCell(2, tcRowSpan, 1, 8, 2, 8)
      Call .TableCell(2, tcRowSpan, 1, 33, 2, 33)
      Call .TableCell(2, tcRowSpan, 1, 36, 2, 36)
      Call .TableCell(12, tcColSpan, 1, 9, 1, 20)
      Call .TableCell(12, tcColSpan, 1, 21, 1, 32)
      Call .TableCell(2, tcColSpan, 1, 34, 1, 35)
      Call .TableCell("ระบบที่ซ่อม", tcText, 1, 9)
      Call .TableCell("เดือนที่เข้าซ่อม", tcText, 1, 21)
      Call .TableCell("ประมาณราคาค่าซ่อม", tcText, 1, 34)
      Call .TableCell(10, tcFontSize, 2, 8, 2, 32)
      Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 36)
      Call .TableCell("เวลา ทำการคน/วัน", tcText, 1, 33)
      Call .TableCell("แผน/ผล", tcText, 1, 8)
      Call .TableCell("มิเตอร์", tcText, 1, 5)
      Call .TableCell("% ความ ก้าว หน้า", tcText, 1, 36)
      
      Call .TableCell(9, tcFontSize, 2, 9)
      Call .TableCell(9, tcFontSize, 2, 10)
      Call .TableCell(9, tcFontSize, 2, 11)
      Call .TableCell(9, tcFontSize, 2, 12)
      Call .TableCell(9, tcFontSize, 2, 13)
      Call .TableCell(9, tcFontSize, 2, 14)
      Call .TableCell(9, tcFontSize, 2, 15)
      Call .TableCell(9, tcFontSize, 2, 16)
      Call .TableCell(9, tcFontSize, 2, 17)
      Call .TableCell(9, tcFontSize, 2, 18)
      Call .TableCell(9, tcFontSize, 2, 19)
      Call .TableCell(9, tcFontSize, 2, 20)
      Call .TableCell(9, tcFontSize, 2, 21)
      Call .TableCell(9, tcFontSize, 2, 22)
      Call .TableCell(9, tcFontSize, 2, 23)
      Call .TableCell(9, tcFontSize, 2, 24)
      Call .TableCell(9, tcFontSize, 2, 25)
      Call .TableCell(9, tcFontSize, 2, 26)
      Call .TableCell(9, tcFontSize, 2, 27)
      Call .TableCell(9, tcFontSize, 2, 28)
      Call .TableCell(9, tcFontSize, 2, 29)
      Call .TableCell(9, tcFontSize, 2, 30)
      Call .TableCell(9, tcFontSize, 2, 31)
      Call .TableCell(9, tcFontSize, 2, 32)
      
'      Call .TableCell(10, tcFontSize, 2, 34)
'      Call .TableCell(10, tcFontSize, 2, 35)
      Call .EndTable
        
'*****************คืนค่าเก่า********************
      .fontBold = blnFBold
      .fontSize = lngFSize
      .TableBorder = tblBorder
'************************************************
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg

End Sub

Private Function Preview_Report(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim i As Long, j As Long, k As Long
Dim sDetail1 As String, sDetail2 As String

   Call SET_FormatPage
   Call SetAllSystem
   With mVSP
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      .StartDoc
'*****************เก็บค่าเก่า********************
      blnFBold = .fontBold
      lngFSize = .fontSize
      tblBorder = .TableBorder
'************************************************
      .FontName = G_FONTNAMEDETAIL
      .fontSize = 10                'edit font detail เป็น 10
      .fontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      For i = 0 To (mCArray.ItemCount / 2) - 1
         If i = (mCArray.ItemCount / 2) - 1 Then   'ถ้าเป็นอันสุดท้าย(2 line) ต้อง check การขึ้นหน้าใหม่ : เผื่อไว้ 2 บรรทัดสำหรับกันตกบรรทัด
            If .currentY + (2 * High2LineFont10) + HighPrintTotal > .PageHeight - .MarginBottom Then
               .NewPage
            End If
         Else
            If .currentY + HighPrintTotal > .PageHeight - .MarginBottom Then
               .NewPage
            End If
         End If
         sDetail1 = MakeDetail((2 * i) + 1)
         sDetail2 = MakeDetail((2 * i) + 2)
         Call PrintDetail(sDetail1, sDetail2)
      Next
      Call PrintTotal
'*****************คืนค่าเก่า********************
      .fontBold = blnFBold
      .fontSize = lngFSize
      .TableBorder = tblBorder
'************************************************
      .EndDoc
   End With
      Call PrintOverlayPageNo(mVSP, , 1150)
   Preview_Report = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Sub SET_FormatPage()
On Error GoTo ErrHandle

With mVSP

    .MarginTop = G_MARGINTOP
    .MarginBottom = G_MARGINBOTTOM
    .MarginLeft = G_MARGINLEFT
    .MarginRight = G_MARGINRIGHT
    .PaperSize = pprA4
    .Orientation = orLandscape
    .TableBorder = tbNone
    
End With
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SET_FormatPage")
    err.Raise gErrhandler.LastErrNo, "SET_FormatPage", gErrhandler.LastErrMsg
End Sub

Private Function MakeDetail(ByVal Index As Long) As String
On Error GoTo ErrHandle

Dim sDetail As String
Dim foundpos As Long
Dim org_no As String
Dim EXCEED As String
Dim mark_name As String
Dim sSystem As String, sSystem_plan As String, sSystem_result As String
Dim i As Long
Dim No As String
mark_name = Replace(mCArray.data(Index, CONST_EQ_MAKE_NAME_MODEL_NAME), "/", "-")
foundpos = InStr(mCArray.data(Index, CONST_EXCEED), "-")
   If Index Mod 2 = 0 Then
      No = ""
   Else
      No = str((Index + 1) / 2)
   End If
   If foundpos > 0 Then
      EXCEED = mCArray.data(Index, CONST_EXCEED)
   Else
      EXCEED = "+" & mCArray.data(Index, CONST_EXCEED)
   End If
   
   Call MakeAction(Trim$(mCArray.data(Index, CONST_MAJOR_ID)))
   
   For i = 0 To UBound(mAllSystem)
      sSystem_plan = sSystem_plan & mAllSystem(i).System_Plan & "|"
      sSystem_result = sSystem_result & mAllSystem(i).System_Result & "|"
   Next
   If Index Mod 2 = 0 Then
      sSystem = sSystem_result
   Else
      sSystem = sSystem_plan
   End If
   sDetail = No & "|" & mCArray.data(Index, CONST_DOH_NO) & "|" & mark_name
   sDetail = sDetail & "|" & mCArray.data(Index, CONST_OWNER_ORG_CODE_SCODE) & "|" & mCArray.data(Index, CONST_METER) & "|" & mCArray.data(Index, CONST_STANDARD) & "|" & EXCEED
   sDetail = sDetail & "|" & mCArray.data(Index, CONST_PLAN_ACTUAL_NAME) & "|" & sSystem & mCArray.data(Index, CONST_MONTH10) & "|" & mCArray.data(Index, CONST_MONTH11)
   sDetail = sDetail & "|" & mCArray.data(Index, CONST_MONTH12) & "|" & mCArray.data(Index, CONST_MONTH1) & "|" & mCArray.data(Index, CONST_MONTH2)
   sDetail = sDetail & "|" & mCArray.data(Index, CONST_MONTH3) & "|" & mCArray.data(Index, CONST_MONTH4) & "|" & mCArray.data(Index, CONST_MONTH5)
   sDetail = sDetail & "|" & mCArray.data(Index, CONST_MONTH6) & "|" & mCArray.data(Index, CONST_MONTH7) & "|" & mCArray.data(Index, CONST_MONTH8)
   sDetail = sDetail & "|" & mCArray.data(Index, CONST_MONTH9) & "|" & mCArray.data(Index, CONST_EFFORT) & "|" & mCArray.data(Index, CONST_EST_REPAIR_EXPENSE) & "|" & mCArray.data(Index, CONST_EST_PART_EXPENSE) & "|" & mCArray.data(Index, CONST_PERCENT)
   
   If mCArray.data(Index, CONST_PLAN_ACTUAL_NAME) Like "ผล" Then
      total_part_expense_result = total_part_expense_result + val(Format_Number(mCArray.data(Index, CONST_EST_PART_EXPENSE), 2, False))
      total_repair_expense_result = total_repair_expense_result + val(Format_Number(mCArray.data(Index, CONST_EST_REPAIR_EXPENSE), 2, False))
   Else
      total_part_expense_plan = total_part_expense_plan + val(Format_Number(mCArray.data(Index, CONST_EST_PART_EXPENSE), 2, False))
      total_repair_expense_plan = total_repair_expense_plan + val(Format_Number(mCArray.data(Index, CONST_EST_REPAIR_EXPENSE), 2, False))
   End If
   
   MakeDetail = sDetail

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Function

Private Sub MakeAction(ByVal sMajor_ID As String)
On Error GoTo ErrHandle
Dim i As Long, k As Long

For k = 0 To UBound(mAllSystem)
   mAllSystem(k).System_Plan = ""
   mAllSystem(k).System_Result = ""
Next

For i = 1 To mCArrayAllDetail.ItemCount
   If Trim$(mCArrayAllDetail.data(i, CONST_MAJOR_ID_D)) = Trim$(sMajor_ID) Then
      For k = 0 To UBound(mAllSystem)
         If Trim$(mCArrayAllDetail.data(i, CONST_EQ_SYSTEM_CODE_D)) = Trim$(mAllSystem(k).System_Code) Then
            If Trim$(mCArrayAllDetail.data(i, CONST_PLAN_NAME_D)) = "X" Then
               mAllSystem(k).System_Plan = "X"
            End If
            If Trim$(mCArrayAllDetail.data(i, CONST_ACTUAL_NAME_D)) = "X" Then
               mAllSystem(k).System_Result = "X"
            End If
            Exit For
         End If
      Next
   End If
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MakeAction")
   err.Raise gErrhandler.LastErrNo, "MakeAction", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTotal()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim total_plan As Double
Dim total_result As Double
Dim textcommit As String
Dim space As String
Dim y1  As Long
Dim REPORT_NAME As String
Dim REPORT_POS As String
Dim REPORT_DATE As String
Dim PS_NAME As String
Dim PS_POS As String
Dim PS_Date As String
Dim sFormat As String
 REPORT_NAME = mPara("REPORT_NAME")
 REPORT_POS = mPara("REPORT_POS")
 REPORT_DATE = mPara("REPORT_DATE")
 PS_NAME = mPara("PS_NAME")
 PS_POS = mPara("PS_POS")
 PS_Date = mPara("PS_DATE")

   With mVSP
'*****************เก็บค่าเก่า********************
      blnFBold = .fontBold
      lngFSize = .fontSize
      tblBorder = .TableBorder
''************************************************

      .TextAlign = taRightMiddle
      .fontBold = False
      .fontSize = 10
      
      total_plan = total_part_expense_plan + total_repair_expense_plan
      total_result = total_part_expense_result + total_repair_expense_result
'      "^48|^26|>33|>33|^21;"
sFormat = "^847|^608|>770|>770|^479" & VSP_NEW_LINE
      .StartTable
      Call .AddTable(sFormat, "", "รวม|แผน|" & Format_Number(str(total_repair_expense_plan)) & "|" & Format_Number(str(total_part_expense_plan)) & "|", mCol, , , , 3515, , True)
      Call .AddTable(sFormat, "", "รวม|ผล|" & Format_Number(str(total_repair_expense_result)) & "|" & Format_Number(str(total_part_expense_result)) & "|", mCol, , , , 3515, , True)
      Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
      Call .TableCell(True, tcFontBold, 1, 1, 2, 1)
      Call .TableCell(12, tcFontSize, 1, 1, 2, 1)
      Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 1)
      .EndTable
      
      .TextAlign = taRightMiddle
      .fontBold = False
      .fontSize = 10
      .StartTable
      Call .AddTable(sFormat, "", "รวม" & vbCrLf & "ทั้งหมด|แผน|||", mCol, , , , 3515, , True)
      Call .AddTable(sFormat, "", "|ผล|||", mCol, , , , 3515, , True)
      Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
      Call .TableCell(2, tcColSpan, 1, 3, 1, 4)
      Call .TableCell(2, tcColSpan, 2, 3, 2, 4)
      Call .TableCell(Format_Number(str(total_plan)), tcText, 1, 3)
      Call .TableCell(Format_Number(str(total_result)), tcText, 2, 3)
      Call .TableCell(True, tcFontBold, 1, 1, 2, 1)
      Call .TableCell(12, tcFontSize, 1, 1, 2, 1)
      Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 1)
      .EndTable
      
      .fontSize = 12
      .TableBorder = tbNone
      .fontBold = False
      
      space = "............................................"
      textcommit = "|ลงชื่อ||ผู้ทำรายงาน||"
      textcommit = textcommit & "ลงชื่อ||ผู้รับรอง|" & VSP_NEW_LINE
      Call .AddTable(CONST_FORMAT_COMMITEE, "", textcommit, mCol, , , , , , True)
      mVSP.penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mCol(), CONST_FORMAT_COMMITEE, 3, 3)
      Call DrawLineHorizonSpecial(mVSP, mCol(), CONST_FORMAT_COMMITEE, 7, 7)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
      
      textcommit = "|(|" & REPORT_NAME & "|)||"
      textcommit = textcommit & "(|" & PS_NAME & "|)|" & VSP_NEW_LINE
      Call .AddTable(CONST_FORMAT_COMMITEE, "", textcommit, mCol, , , , , , True)
      mVSP.penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mCol(), CONST_FORMAT_COMMITEE, 3, 3)
      Call DrawLineHorizonSpecial(mVSP, mCol(), CONST_FORMAT_COMMITEE, 7, 7)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
     
      textcommit = "|ตำแหน่ง|" & REPORT_POS & "|||"
      textcommit = textcommit & "ตำแหน่ง|" & PS_POS & "||" & VSP_NEW_LINE
      Call .AddTable(CONST_FORMAT_COMMITEE, "", textcommit, mCol, , , , , , True)
      mVSP.penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mCol(), CONST_FORMAT_COMMITEE, 3, 3)
      Call DrawLineHorizonSpecial(mVSP, mCol(), CONST_FORMAT_COMMITEE, 7, 7)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid
      
      textcommit = "|วันที่|" & REPORT_DATE & "|||"
      textcommit = textcommit & "วันที่|" & PS_Date & "||" & VSP_NEW_LINE
      Call .AddTable(CONST_FORMAT_COMMITEE, "", textcommit, mCol, , , , , , True)
      mVSP.penStyle = psDot
      y1 = mVSP.currentY
      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mCol(), CONST_FORMAT_COMMITEE, 3, 3)
      Call DrawLineHorizonSpecial(mVSP, mCol(), CONST_FORMAT_COMMITEE, 7, 7)
      mVSP.currentY = y1
      mVSP.penStyle = psSolid

'*****************คืนค่าเก่า********************
      .fontBold = blnFBold
      .fontSize = lngFSize
      .TableBorder = tblBorder
'************************************************
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail(ByVal sDetail1 As String, ByVal sDetail2 As String)
On Error GoTo ErrHandle

Dim i As Long
   With mVSP
      .StartTable
      Call .AddTable(CONST_FORMAT_DETAIL, "", sDetail1, mCol, , , , , , True)
      Call .AddTable(CONST_FORMAT_DETAIL, "", sDetail2, mCol, , , , , , True)
      For i = 1 To 7
         Call .TableCell(2, tcRowSpan, 1, i, 2, i)
      Next
'      Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 7)
      .EndTable
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Printdetail")
   err.Raise gErrhandler.LastErrNo, "Printdetail", gErrhandler.LastErrMsg
End Sub
