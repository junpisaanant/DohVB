VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF503"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSF503"
Private Const SCREEN_ID As String = "EMSF503"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private mCArray As CGrdArray
Private mCArrayAllDetail As CGrdArray
Private mGridIndex As Long
Private total_budget_part As Double
Private total_budget_repair As Double
Private recordPerPage As Long
Private countRec As Long
Private count As Long
Private isLastRec As Boolean
Private textCommitHeight As Double
Private Const High_Font10 = 272     'ได้มาจากการคำนวน
Private Const High_PrintTotal = 1928   'ได้มาจากการคำนวน

'ฟอร์แมทส่วนผู้ลงนาม (134)
Private Const FORMAT_COMMIT As String = "8|>8|^18|<9|2|>8|^18|<9|1|>8|^18|<9|18" & VSP_NEW_LINE

Private Type TypeSystem
   System_Code As String
   System_Repair As String
End Type

Private mAllSystem() As TypeSystem

Private Const CONST_FONT_THIS_BODY = 14

Private Const CONST_FORMAT_HEADER_TABLE = "^70|^30" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE_2 = "^^70|^10|^10|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE = "^25|^40|^50|^26|^15|^15|^15|^15|^15|^15|^15|^15|^17|^15|^15|^15|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^25|^38|^38|^35|^35" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "^25|^40|<50|^26|^15|^15|^15|^15|^15|^15|^15|^15|^17|^15|^15|^15|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^25|>38|>38|^35|^35" & VSP_NEW_LINE
Private Const CONST_FORMAT_TOTAL = "^1176|>912|>912" & VSP_NEW_LINE
Private Const CONST_FORMAT_COMMIT = "^20|^20|^20|^20|^20|" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 53
Private Const CONST_FLAG_YEARLY_NAME = 0             '[n] Flag ประจำปีY: ประจำปีN: ระหว่างปี
Private Const CONST_STATUS_NAME = 1                  '[n]   สถานะการอนุมัติW: รออนุมัติA: อนุมัติD: ไม่อนุมัติX: ยกเลิกอนุมัติ
Private Const CONST_EQ_ORDER = 2                     '[n] ความสำคัญในการซ่อมปรับปรุงสภาพ
Private Const CONST_DOH_NO = 3                       '[n]   หมายเลขเครื่องจักรกล
Private Const CONST_DOH_NAME = 4                     '[n] ชื่อเครื่องจักรกล
Private Const CONST_EQ_MAKE_NAME_MODEL_NAME = 5       '[n]   ยี่ห้อ / '[n]  รุ่น
Private Const CONST_OWNER_ORG_CODE_SCODE = 6         '[n] สังกัดหน่วยงาน
Private Const CONST_ORG_CODE_SCODE_PLAN = 7
Private Const CONST_METER = 8                        '[n] มิเตอร์
Private Const CONST_EXCEED_NAME = 9                  '[n]   เกิน อายุที่ VB ถ้า EXCEED[i] > 0 ให้แสดง เกิน
Private Const CONST_MONTH10 = 10                      '[n]  เดือนที่คาดว่าจะซ่อม เดือน 10Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH11 = 11                      '[n]  เดือนที่คาดว่าจะซ่อม เดือน 11Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH12 = 12                      '[n]  เดือนที่คาดว่าจะซ่อม เดือน 12Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH1 = 13                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 1Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH2 = 14                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 2Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH3 = 15                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 3Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH4 = 16                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 4Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH5 = 17                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 5Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH6 = 18                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 6Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH7 = 19                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 7Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH8 = 20                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 8Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH9 = 21                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 9Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_TOTAL = 22                        'ประมาณค่าจ่างซ่อม + ประมาณค่าอะไหล่
Private Const CONST_EFFORT = 23                       '[n]   เวลาทำการ (คน / วัน)
Private Const CONST_BUDGET_REPAIR = 24                '[n]  งบประมาณค่าจ้างซ่อม
Private Const CONST_BUDGET_PART = 25                  '[n] งบประมาณค่าอะไหล่
Private Const CONST_APPROVE_DATE = 26                 '[n]   วันที่อนุมัติ/ไม่อนุมัติ
Private Const CONST_ORG_CODE_SCODE_REPAIR = 27        '[n]   รหัส ของหน่วยงานที่ให้ซ่อม
Private Const CONST_REMARK_REQ = 28                   '[n]  เหตุผลเพิ่มเติม
Private Const CONST_DOH_ID = 29                       '[n]   ID ของ เครื่องจักรกล
Private Const CONST_MAJOR_ID = 30                     '[n]   ID ของ MAJOR_ID
Private Const CONST_FLAG_YEARLY = 31                  '[n] Flag ประจำปีY: ประจำปีN: ระหว่างปี
Private Const CONST_OWNER_ORG_ID = 32                 '[n] ID ของ หน่วยงานที่เครื่องจักรกลสังกัด
Private Const CONST_EXCEED = 33                       '[n]   เกิน อายุที่ VB ถ้า EXCEED[i] > 0 ให้แสดง เกิน
Private Const CONST_STATUS = 34                       '[n]   สถานะการอนุมัติW: รออนุมัติA: อนุมัติD: ไม่อนุมัติX: ยกเลิกอนุมัติ
Private Const CONST_REQ_CREATE_USER = 35              '[n]   รหัสผู้ใช้ ที่ทำแผนซ่อมปรับปรุงสภาพ
Private Const CONST_REQ_CREATE_DATETIME = 36          '[n]  วันเวลา ที่ทำแผนซ่อมปรับปรุงสภาพ
Private Const CONST_REQ_UPDATE_USER = 37              '[n]   รหัสผู้ใช้ ที่เปลี่ยนแผนซ่อมฯ
Private Const CONST_REQ_UPDATE_DATETIME = 38          '[n]  วันเวลา ที่เปลี่ยนแผนซ่อมปรับปรุงสภาพ
Private Const CONST_FLAG_OWNER_REPAIR = 39            '[n] Flag ให้หน่วยงานซ่อมY = ซ่อมเองN = หน่วยงานอื่นซ่อม
Private Const CONST_ORG_ID_REPAIR = 40                '[n]  Id ของหน่วยงานที่ให้ซ่อม
Private Const CONST_EST_REPAIR_EXPENSE = 41           '[n]   ประมาณค่าจ่างซ่อม
Private Const CONST_EST_PART_EXPENSE = 42             '[n]  ประมาณค่าอะไหล่
Private Const CONST_APP_CREATE_USER = 43              '[n]   รหัสผู้ใช้ ที่อนุมัติเครื่องจักรให้ซ่อมปรับปรุงสภาพ
Private Const CONST_APP_CREATE_DATETIME = 44          '[n]  วันเวลา ที่อนุมัติเครื่องจักรให้ซ่อมปรับปรุงสภาพ
Private Const CONST_AMOUNT = 45  'วงเงินการซ่อมปรับปรุงสภาพ
Private Const CONST_CANCEL_DATE = 46  'วันที่ยกเลิกอนุมัติ
Private Const CONST_CANCEL_REMARK = 47  'หมายเหตุยกเลิกอนุมัติ
Private Const CONST_ORG_NAME_REPAIR = 48 'ชื่อหน่วยงานที่ให้ซ่อม
Private Const CONST_ECO_LIFE_DOH = 49 'อายุการใช้งาน
Private Const CONST_INCREASE_AGE = 50 'INCREASE_AGE
Private Const CONST_OWNER_ORG_NAME = 51 'OWNER_ORG_NAME
Private Const CONST_ORG_ID_PLAN = 52
Private Const CONST_COL_COUNT_D = 4
Private Const CONST_EQ_SYSTEM_CODE_D = 0 '[n] รหัสระบบ
Private Const CONST_REPAIR_D = 1 ' ซ่อม
Private Const CONST_EQ_SYSTEM_ID_D = 2 '[n]   ID ของ ระบบที่ซ่อม
Private Const CONST_MAJOR_ID_D = 3 '[n] ID ของ MAJOR_ID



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
   err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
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
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_CGridArray", gErrhandler.LastErrMsg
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

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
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
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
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

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   Dim blnFBold As Boolean
   Dim lngFSize As Long
   Dim tblBorder As TableBorderSettings
   
   Dim beforeCurrentY As Long
   Dim commitCurrentY As Long
   
   Dim printData As String
   Dim printFormat As String
   Dim adjustName As String
   Dim adjustPos As String

   printFormat = FORMAT_COMMIT
   adjustName = "0.95"
   adjustPos = "0.85"

   With mVSP
'*****************เก็บค่าเก่า********************
      blnFBold = .fontBold
      lngFSize = .fontSize
      tblBorder = .TableBorder
'************************************************
      
      .fontSize = 12
      .TableBorder = tbNone
      .fontBold = False
      
      printData = "||||||||||||"
      .AddTable printFormat, "", printData, mCol
      .AddTable printFormat, "", printData, mCol
      
      printData = "|ลงชื่อ||ผู้ทำรายงาน||ลงชื่อ||ผู้ตรวจสอบ||ลงชื่อ||ผู้อนุมัติแผน|"
      .AddTable printFormat, "", printData, mCol
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 3, 3
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 7, 7
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 11, 11
      .currentY = beforeCurrentY
      .penStyle = psSolid
      
      'ค่า Y ที่จุดเริ่ม
      commitCurrentY = .currentY
      
      'print Report Part
      printData = "|(|" & mPara("ReportName") & "|)|||||||||"
      .AddTable_MAdj printFormat, printData, mCol, "||" & adjustName & "||||||||||"
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 3, 3
      .currentY = beforeCurrentY
      .penStyle = psSolid
      
      printData = "|ตำแหน่ง|" & mPara("ReportPos") & "||||||||||"
      .AddTable_MAdj printFormat, printData, mCol, "||" & adjustPos & "||||||||||"
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 3, 3
      .currentY = beforeCurrentY
      .penStyle = psSolid
      
      printData = "|วันที่|" & mPara("ReportDate") & "||||||||||"
      .AddTable printFormat, "", printData, mCol
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 3, 3
      .currentY = beforeCurrentY
      .penStyle = psSolid
      
      .currentY = commitCurrentY
      
      'print Audit Part
      printData = "|||||(|" & mPara("AuditName") & "|)|||||"
      .AddTable_MAdj printFormat, printData, mCol, "||||||" & adjustName & "||||||"
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 7, 7
      .currentY = beforeCurrentY
      .penStyle = psSolid
      
      printData = "|||||ตำแหน่ง|" & mPara("AuditPos") & "||||||"
      .AddTable_MAdj printFormat, printData, mCol, "||||||" & adjustPos & "||||||"
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 7, 7
      .currentY = beforeCurrentY
      .penStyle = psSolid
      
      printData = "|||||วันที่|" & mPara("AuditDate") & "||||||"
      .AddTable printFormat, "", printData, mCol
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 7, 7
      .currentY = beforeCurrentY
      .penStyle = psSolid
      
      .currentY = commitCurrentY
      
      'print Approve Part
      printData = "|||||||||(|" & mPara("ApprName") & "|)|"
      .AddTable_MAdj printFormat, printData, mCol, "||||||||||" & adjustName & "||"
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 11, 11
      .currentY = beforeCurrentY
      .penStyle = psSolid
      
      printData = "|||||||||ตำแหน่ง|" & mPara("ApprPos") & "||"
      .AddTable_MAdj printFormat, printData, mCol, "||||||||||" & adjustPos & "||"
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 11, 11
      .currentY = beforeCurrentY
      .penStyle = psSolid
      
      printData = "|||||||||วันที่|" & mPara("ApprDate") & "||"
      .AddTable printFormat, "", printData, mCol
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 11, 11
      .currentY = beforeCurrentY
      .penStyle = psSolid
          
'*****************คืนค่าเก่า********************
      .fontBold = blnFBold
      .fontSize = lngFSize
      .TableBorder = tblBorder
'************************************************
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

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
Dim sTemp As String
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
Dim strFormat As String
Dim strprint As String
Dim TextTable As String
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ในเงินทุน
      sCaption1 = gBudgetEquipType.NonGov_Desc & "ค่าเครื่องจักรกล ของกรมทางหลวง"
   Else
      sCaption1 = gBudgetEquipType.Gov_Desc & "ค่าเครื่องจักรกล ของกรมทางหลวง"
   End If
   sCaption2 = "แผนซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะที่ได้รับอนุมัติ"     'แผนซ่อมปรับปรุงสภาพเครื่องจักรและยานพาหนะที่ได้รับอนุมัติ
   sCaption3 = "ประจำปีงบประมาณ " & mPara("YEAR_REPORT") 'ประจำปีงบประมาณ..........
   sTemp = mPara("ORG_code_and_name")
   ORG_CODE_AND_NAME = mPara("ORG_code_and_name")
   foundpos = InStr(ORG_CODE_AND_NAME, "-")
   Org_Code = Left(ORG_CODE_AND_NAME, foundpos - 1)
   foundpos2 = InStr(ORG_CODE_AND_NAME, ":")
   ORG_NAME = Right(ORG_CODE_AND_NAME, Len(ORG_CODE_AND_NAME) - (foundpos2 + 1))
   ORG_CODE_1 = mID(Org_Code, 1, 1)
   ORG_CODE_2 = mID(Org_Code, 2, 1)
   ORG_CODE_3 = mID(Org_Code, 3, 1)
   sCaption4 = "ดำเนินการโดย " & ORG_NAME          'ดำเนินการโดย....................

   With mVSP
'*****************เก็บค่าเก่า********************
      blnFBold = .fontBold
      lngFSize = .fontSize
      tblBorder = .TableBorder
'************************************************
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
      TextTable = ORG_NAME & "|" & ORG_CODE_1 & "|" & ORG_CODE_2 & "|" & ORG_CODE_3
        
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
      
'***************** บรรทัด 1 ********************
'      .FontName = G_FONTNAMETOP
'      .FontBold = G_FONTBOLDTOP  'true
'      .FontSize = G_FONTSIZETOP  '16
'      .TableBorder = tbNone
'      .TextAlign = taCenterMiddle
'      .Text = sCaption1
'
'      .FontBold = False
'      .FontSize = CONST_FONT_THIS_BODY
'      .TextAlign = taRightMiddle
'      .Text = "แบบ S-4" & vbCrLf
''***************** บรรทัด 2 ********************
'      .FontBold = G_FONTBOLDTOP  'true
'      .FontSize = G_FONTSIZETOP  '16
'      .TextAlign = taCenterMiddle
'      .Text = sCaption2
'
'      .FontBold = False
'      .FontSize = CONST_FONT_THIS_BODY
'      .TextAlign = taRightMiddle
'      .Text = " " & vbCrLf
''***************** บรรทัด 3 ********************
'      Y = .currentY
'      .TextAlign = taLeftMiddle
'      .TableBorder = tbAll
'      Call .AddTable(CONST_FORMAT_HEADER_TABLE, " ", "หน่วยงาน|รหัส", mCol, , , , 4000, , True)
'
'      .currentY = Y
'      .FontBold = G_FONTBOLDTOP  'true
'      .FontSize = G_FONTSIZETOP  '16
'      .TextAlign = taCenterTop
'      .Text = sCaption3
'
'      .FontBold = False
'      .FontSize = 12
'      .TextAlign = taRightMiddle
'      .Text = "วันที่พิมพ์ " & mPara("DATE_TIME") & vbCrLf
''***************** บรรทัด 4 ********************
'      Y = .currentY
'      .TextAlign = taLeftMiddle
'      .TableBorder = tbAll
'      TextTable = ORG_NAME & "|" & ORG_CODE_1 & "|" & ORG_CODE_2 & "|" & ORG_CODE_3
'      Call .AddTable(CONST_FORMAT_HEADER_TABLE_2, " ", TextTable, mCol, , , , 4000, , True)
'
'      .currentY = Y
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

      sCaption = "|หมายเลขเครื่องจักรกล|ยี่ห้อ / รุ่น|สังกัด||||||||||||||||||||||||||||หน่วยงานที่ซ่อม|หมายเหตุ"
      Call .StartTable
      Call .AddTable(CONST_FORMAT_TABLE, "", sCaption, mCol, , , , , , True)
      Call .AddTable(CONST_FORMAT_TABLE, "", "||||" & sSystem & "10|11|12|1|2|3|4|5|6|7|8|9||ค่าจ้างซ่อม|ค่าอะไหล่||", mCol, , , , , False, True)
      Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
      Call .TableCell(2, tcRowSpan, 1, 2, 2, 2)
      Call .TableCell(2, tcRowSpan, 1, 3, 2, 3)
      Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
      Call .TableCell(2, tcRowSpan, 1, 29, 2, 29)
      Call .TableCell(2, tcRowSpan, 1, 32, 2, 32)
      Call .TableCell(2, tcRowSpan, 1, 33, 2, 33)
      Call .TableCell(12, tcColSpan, 1, 5, 1, 16)
      Call .TableCell(12, tcColSpan, 1, 17, 1, 28)
      Call .TableCell(2, tcColSpan, 1, 30, 1, 31)
      Call .TableCell("ระบบที่ซ่อม", tcText, 1, 5)
      Call .TableCell("เดือนที่เข้าซ่อม", tcText, 1, 17)
      Call .TableCell("งบประมาณที่ให้ (บาท)", tcText, 1, 30)
      Call .TableCell(10, tcFontSize, 2, 5, 2, 28)
      Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 33)
      Call .TableCell("ลำดับ" & vbCrLf & "ความ" & vbCrLf & "สำคัญ", tcText, 1, 1)
      Call .TableCell("เวลา ทำการ คน-วัน", tcText, 1, 29)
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
Dim i As Long
Dim HeightDetail As Double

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
      
      Dim tmpStat As String
      For i = 1 To mCArray.ItemCount 'นับว่ามีจำนวนที่ต้องพิมพ์เท่าไร
         If mCArray.data(i, CONST_STATUS) = "A" Or mCArray(i, CONST_STATUS) = "X" Then
            countRec = countRec + 1
         End If
         tmpStat = tmpStat & mCArray.data(i, CONST_STATUS) & "|"
      Next
      
      'Debug.Print (tmpStat) 'สถานะทุกตัว
      
      recordPerPage = 0
      textCommitHeight = GetCommitTextHeight(12, False)
      
      For i = 1 To mCArray.ItemCount
         HeightDetail = 0
         isLastRec = False
         
         If mCArray.data(i, CONST_STATUS) = "A" Or mCArray(i, CONST_STATUS) = "X" Then
            count = count + 1
            If count = countRec Then   'ถ้าเป็น อันสุดท้ายต้อง check ขึ้นหน้าใหม่
               isLastRec = True
            End If
            Call PrintDetail(i)
         End If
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

Private Sub PrintDetail(ByVal index As Long)
On Error GoTo ErrHandle

Dim sDetail As String
Dim foundpos As Long
Dim mark_name As String
Dim sSystem As String
Dim i As Long
Dim cancel_date As String
Dim HeightDetail As Double
Dim calNewPage As Double

   foundpos = InStr(mCArray.data(index, CONST_APP_CREATE_DATETIME), ":")
   cancel_date = Trim$(mCArray.data(index, CONST_CANCEL_DATE))
   mark_name = Replace(mCArray.data(index, CONST_EQ_MAKE_NAME_MODEL_NAME), "/", "-")
   Call MakeAction(Trim$(mCArray.data(index, CONST_MAJOR_ID)))

   For i = 0 To UBound(mAllSystem)
      sSystem = sSystem & mAllSystem(i).System_Repair & "|"
   Next
   'high font 10 => 272
   mVSP.fontSize = 10 ' edit ให้เป็น 10
   
   sDetail = mCArray.data(index, CONST_EQ_ORDER) & "|" & mCArray.data(index, CONST_DOH_NO) & "|" & mark_name
   sDetail = sDetail & "|" & mCArray.data(index, CONST_OWNER_ORG_CODE_SCODE) & "|" & sSystem & mCArray.data(index, CONST_MONTH10) & "|" & mCArray.data(index, CONST_MONTH11)
   sDetail = sDetail & "|" & mCArray.data(index, CONST_MONTH12) & "|" & mCArray.data(index, CONST_MONTH1) & "|" & mCArray.data(index, CONST_MONTH2)
   sDetail = sDetail & "|" & mCArray.data(index, CONST_MONTH3) & "|" & mCArray.data(index, CONST_MONTH4) & "|" & mCArray.data(index, CONST_MONTH5)
   sDetail = sDetail & "|" & mCArray.data(index, CONST_MONTH6) & "|" & mCArray.data(index, CONST_MONTH7) & "|" & mCArray.data(index, CONST_MONTH8)
   sDetail = sDetail & "|" & mCArray.data(index, CONST_MONTH9) & "|" & mCArray.data(index, CONST_EFFORT) & "|" & mCArray.data(index, CONST_BUDGET_REPAIR)
   sDetail = sDetail & "|" & mCArray.data(index, CONST_BUDGET_PART) & "|" & mCArray.data(index, CONST_ORG_CODE_SCODE_REPAIR)
   
   If mCArray(index, CONST_STATUS) = "X" And Len(cancel_date) = 0 Then
      sDetail = sDetail & "|ยกเลิก"
   ElseIf mCArray(index, CONST_STATUS) = "X" Then
      sDetail = sDetail & "|ยกเลิก เมื่อวันที่ " & cancel_date
   Else
      sDetail = sDetail & "|"
   End If
   
   total_budget_part = total_budget_part + val(Format_Number(mCArray.data(index, CONST_BUDGET_PART), 2, False))
   total_budget_repair = total_budget_repair + val(Format_Number(mCArray.data(index, CONST_BUDGET_REPAIR), 2, False))
   
   HeightDetail = 0
   CalTextHeight CONST_FORMAT_DETAIL, sDetail, HeightDetail
   
   calNewPage = HeightDetail + textCommitHeight
   If isLastRec Then
      calNewPage = calNewPage + GetTotalTextHeight(10, False)
   End If
   
   If mVSP.currentY + calNewPage > mVSP.PageHeightBeforeNewPage Then
      mVSP.NewPage
   End If
   
   Call mVSP.AddTable(CONST_FORMAT_DETAIL, "", sDetail, mCol, , , , , False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub
Private Sub MakeAction(ByVal sMajor_ID As String)
On Error GoTo ErrHandle

Dim i As Long, k As Long
   For k = 0 To UBound(mAllSystem)
      mAllSystem(k).System_Repair = ""
   Next
   
   For i = 1 To mCArrayAllDetail.ItemCount
      If Trim$(mCArrayAllDetail.data(i, CONST_MAJOR_ID_D)) = Trim$(sMajor_ID) Then
            For k = 0 To UBound(mAllSystem)
               If Trim$(mCArrayAllDetail.data(i, CONST_EQ_SYSTEM_CODE_D)) = Trim$(mAllSystem(k).System_Code) Then
                   mAllSystem(k).System_Repair = "X"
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
Dim totalall As Double
Dim X As Long
Dim Y As Long
Dim margin_left As Long
Dim margin_right As Long
Dim space As String
Dim textcommit As String
Dim y1 As Long

   totalall = total_budget_part + total_budget_repair
   space = "..................................................."
      textcommit = space & vbCrLf & "ผู้ทำรายงาน|" & space & vbCrLf & "วค.บก.|" & space & vbCrLf
      textcommit = textcommit & "วบก.|" & space & vbCrLf & "ผสก.|"

   With mVSP
'*****************เก็บค่าเก่า********************
      blnFBold = .fontBold
      lngFSize = .fontSize
      tblBorder = .TableBorder
'************************************************

      margin_left = .MarginLeft
      margin_right = .MarginRight

      .fontBold = False
      .fontSize = 10
      .MarginRight = .MarginRight + 1680
      .StartTable
      .TableBorder = tbAll
      .TextAlign = taRightMiddle
      Call .AddTable(CONST_FORMAT_TOTAL, "", "รวม|" & Format_Number(str(total_budget_repair)) & "|" & Format_Number(str(total_budget_part)), mCol, , , , 3000, , True)
      Call .AddTable(CONST_FORMAT_TOTAL, "", "รวมทั้งหมด||", mCol, , , , 3000, , True)
      Call .TableCell(2, tcColSpan, 2, 2, 2, 3)
      Call .TableCell(Format_Number(str(totalall)), tcText, 2, 2)
      Call .TableCell(True, tcFontBold, 1, 1, 2, 1)
      Call .TableCell(12, tcFontSize, 1, 1, 2, 1)
      .EndTable
      .MarginLeft = margin_left
      .MarginRight = margin_right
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

Private Function GetCommitTextHeight(ByVal fontSize As Integer, ByVal fontBold As Boolean) As Double
   Dim formatPrnt, textCal As String
   Dim textHeight As Double
   Dim tmpFontSize As Integer
   Dim tmpFontBold As Boolean
   
   formatPrnt = FORMAT_COMMIT
   tmpFontSize = mVSP.fontSize
   tmpFontBold = mVSP.fontBold
   mVSP.fontSize = fontSize
   mVSP.fontBold = fontBold
   
   textHeight = 0
   
   textCal = "||||||||||||"
   CalTextHeight formatPrnt, textCal, textHeight
   CalTextHeight formatPrnt, textCal, textHeight
   
   textCal = "|ลงชื่อ||ผู้ทำรายงาน||ลงชื่อ||ผู้ตรวจสอบ||ลงชื่อ||ผู้อนุมัติแผน|"
   CalTextHeight formatPrnt, textCal, textHeight
   textCal = "|(|" & mPara("ReportName") & "|)||(|" & mPara("AuditName") & "|)||(|" & mPara("ApprName") & "|)|"
   CalTextHeight formatPrnt, textCal, textHeight, , "||0.95||||0.95||||0.95||"
   
   textCal = "|ตำแหน่ง|" & mPara("ReportPos") & "|||ตำแหน่ง|" & mPara("AuditPos") & "|||ตำแหน่ง|" & mPara("ApprPos") & "||"
   'ถ้า commit addtable แบบมี adjust ต้อง cal adjust ตาม
   CalTextHeight formatPrnt, textCal, textHeight, , "||0.85||||0.85||||0.85||"
   
   textCal = "|วันที่|" & mPara("ReportDate") & "|||วันที่|" & mPara("AuditDate") & "|||วันที่|" & mPara("ApprDate") & "||"
   CalTextHeight formatPrnt, textCal, textHeight

   mVSP.fontSize = tmpFontSize
   mVSP.fontBold = tmpFontBold
   
   GetCommitTextHeight = textHeight
End Function

Private Function GetTotalTextHeight(ByVal fontSize As Integer, ByVal fontBold As Boolean) As Double
   Dim formatPrnt, textCal As String
   Dim textHeight As Double
   Dim totPart, totRepair, totAll As Double
   Dim i As Integer
   Dim tmpFontSize As Integer
   Dim tmpFontBold As Boolean
   
   formatPrnt = CONST_FORMAT_TOTAL
   tmpFontSize = mVSP.fontSize
   tmpFontBold = mVSP.fontBold
   mVSP.fontSize = fontSize
   mVSP.fontBold = fontBold
   textHeight = 0
   
   For i = 1 To mCArray.ItemCount
      If mCArray.data(i, CONST_STATUS) = "A" Or mCArray(i, CONST_STATUS) = "X" Then
         totPart = totPart + val(UnFormat_Number(mCArray.data(i, CONST_BUDGET_PART)))
         totRepair = totRepair + val(UnFormat_Number(mCArray.data(i, CONST_BUDGET_REPAIR)))
      End If
   Next
   
   totAll = totPart + totRepair

   textCal = "รวม|" & Format_Number(str(totRepair)) & "|" & Format_Number(str(totPart))
   CalTextHeight formatPrnt, textCal, textHeight, 3000

   textCal = "รวมทั้งหมด|" & totAll & "|"
   CalTextHeight formatPrnt, textCal, textHeight, 3000

   mVSP.fontSize = tmpFontSize
   mVSP.fontBold = tmpFontBold

   GetTotalTextHeight = textHeight
End Function

Private Sub CalTextHeight(ByVal textFormat As String, ByVal textCal As String, ByRef textHeight As Double, Optional ByVal width As Long = 0, Optional ByVal adjust As String = "")
   Dim calWidth As Long
   
   If width > 0 Then
      calWidth = width
   Else
      calWidth = mVSP.PageWidth - mVSP.MarginLeft - mVSP.MarginRight
   End If
   
   If adjust <> "" Then
      mVSP.CalcTable = VSP_CalTable(textFormat, calWidth, mCol, VSP_NEW_LINE) & textCal
      textHeight = textHeight + mVSP.TextHei
   Else
      CalTable mVSP, mCol, textFormat, textCal, textHeight, adjust
   End If
End Sub
    

