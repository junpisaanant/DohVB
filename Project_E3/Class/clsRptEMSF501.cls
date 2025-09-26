VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF501"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSF501"
Private Const SCREEN_ID As String = "EMSF501"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private mCArray As CGrdArray
Private mCArrayAllDetail As CGrdArray
Private total_part_expense As Double
Private total_part_expense_period As Double
Private total_repair_expense As Double
Private total_repair_expense_period As Double
Private mGridIndex As Long
Private FlagBetween As Boolean
Private Const High_Font10 = 272        'ได้มาจากการคำนวน
Private Const High_PrintTotal = 1264   'ได้มาจากการคำนวน

'ฟอร์แมทส่วนผู้ลงนาม
Private Const FORMAT_COMMIT As String = "12|>6|^18|<8|6|>6|^18|<6|20" & VSP_NEW_LINE

Private Type TypeSystem
   System_Code As String
   System_Repair As String
End Type

Private PlanId As String
Private Period As String
Private SignName As String
Private SignPos As String
Private signDate As String
Private psName As String
Private psPos As String
Private psDate As String

Private mOverleyY As Long
Private mAllSystem() As TypeSystem

Private Const CONST_FONT_THIS_BODY = 14
Private Const CONST_FONT_TABLE = 14
Private Const CONST_FORMAT_HEADER_TABLE = "^70|^30" & VSP_NEW_LINE
Private Const CONST_FORMAT_HEADER_TABLE_2 = "<70|^10|^10|^10" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE = "^25|^45|^45|^26|^30|^22|^20|^15|^15|^15|^15|^15|^15|^15|^15|^17|^15|^15|^15|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^25|^40|^40" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "^25|^45|<45|^26|^30|^22|^20|^15|^15|^15|^15|^15|^15|^15|^15|^17|^15|^15|^15|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^25|>40|>40" & VSP_NEW_LINE
Private Const CONST_FORMAT_TOTAL = "^1144|>938|>938" & VSP_NEW_LINE
Private Const CONST_FORMAT_TOTAL_2 = "^1144|>1876" & VSP_NEW_LINE
Private Const CONST_FORMAT_COMMIT = "^20|<20|^5|<20|^20|^15" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 56
Private Const CONST_FLAG_YEARLY_NAME = 0             '[n] Flag ประจำปีY: ประจำปีN: ระหว่างปี
Private Const CONST_STATUS_NAME = 1                  '[n]   สถานะการอนุมัติW: รออนุมัติA: อนุมัติD: ไม่อนุมัติX: ยกเลิกอนุมัติ
Private Const CONST_EQ_ORDER = 2                     '[n] ความสำคัญในการซ่อมปรับปรุงสภาพ
Private Const CONST_DOH_NO = 3                       '[n]   หมายเลขเครื่องจักรกล
Private Const CONST_DOH_NAME = 4                     '[n] ชื่อเครื่องจักรกล
Private Const CONST_EQ_MAKE_NAME_MODEL_NAME = 5       '[n]   ยี่ห้อ / '[n]  รุ่น
Private Const CONST_OWNER_ORG_CODE_SCODE = 6         '[n] สังกัดหน่วยงาน
Private Const CONST_METER = 7                        '[n] มิเตอร์
Private Const CONST_EXCEED_NAME = 8                  '[n]   เกิน อายุที่ VB ถ้า EXCEED[i] > 0 ให้แสดง เกิน
Private Const CONST_MONTH10 = 9                      '[n]  เดือนที่คาดว่าจะซ่อม เดือน 10Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH11 = 10                      '[n]  เดือนที่คาดว่าจะซ่อม เดือน 11Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH12 = 11                      '[n]  เดือนที่คาดว่าจะซ่อม เดือน 12Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH1 = 12                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 1Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH2 = 13                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 2Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH3 = 14                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 3Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH4 = 15                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 4Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH5 = 16                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 5Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH6 = 17                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 6Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH7 = 18                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 7Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH8 = 19                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 8Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH9 = 20                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 9Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_TOTAL = 21                        'ประมาณค่าจ่างซ่อม + ประมาณค่าอะไหล่
Private Const CONST_EFFORT = 22                       '[n]   เวลาทำการ (คน / วัน)
Private Const CONST_EST_REPAIR_EXPENSE = 23           '[n]   ประมาณค่าจ่างซ่อม
Private Const CONST_EST_PART_EXPENSE = 24             '[n]  ประมาณค่าอะไหล่
Private Const CONST_REMARK_REQ = 25                   '[n]  เหตุผลเพิ่มเติม
Private Const CONST_DOH_ID = 26                       '[n]   ID ของ เครื่องจักรกล
Private Const CONST_MAJOR_ID = 27                     '[n]   ID ของ MAJOR_ID
Private Const CONST_FLAG_YEARLY = 28                  '[n] Flag ประจำปีY: ประจำปีN: ระหว่างปี
Private Const CONST_OWNER_ORG_ID = 29                 '[n] ID ของ หน่วยงานที่เครื่องจักรกลสังกัด
Private Const CONST_EXCEED = 30                       '[n]   เกิน อายุที่ VB ถ้า EXCEED[i] > 0 ให้แสดง เกิน
Private Const CONST_STATUS = 31                       '[n]   สถานะการอนุมัติW: รออนุมัติA: อนุมัติD: ไม่อนุมัติX: ยกเลิกอนุมัติ
Private Const CONST_REQ_CREATE_USER = 32              '[n]   รหัสผู้ใช้ ที่ทำแผนซ่อมปรับปรุงสภาพ
Private Const CONST_REQ_CREATE_DATETIME = 33          '[n]  วันเวลา ที่ทำแผนซ่อมปรับปรุงสภาพ
Private Const CONST_REQ_UPDATE_USER = 34              '[n]   รหัสผู้ใช้ ที่เปลี่ยนแผนซ่อมฯ
Private Const CONST_REQ_UPDATE_DATETIME = 35          '[n]  วันเวลา ที่เปลี่ยนแผนซ่อมปรับปรุงสภาพ
Private Const CONST_APPROVE_DATE = 36                 '[n]   วันที่อนุมัติ/ไม่อนุมัติ
Private Const CONST_FLAG_OWNER_REPAIR = 37            '[n] Flag ให้หน่วยงานซ่อมY = ซ่อมเองN = หน่วยงานอื่นซ่อม
Private Const CONST_ORG_ID_REPAIR = 38                '[n]  Id ของหน่วยงานที่ให้ซ่อม
Private Const CONST_ORG_CODE_SCODE_REPAIR = 39        '[n]   รหัส ของหน่วยงานที่ให้ซ่อม
Private Const CONST_BUDGET_REPAIR = 40                '[n]  งบประมาณค่าจ้างซ่อม
Private Const CONST_BUDGET_PART = 41                  '[n] งบประมาณค่าอะไหล่
Private Const CONST_APP_CREATE_USER = 42              '[n]   รหัสผู้ใช้ ที่อนุมัติเครื่องจักรให้ซ่อมปรับปรุงสภาพ
Private Const CONST_APP_CREATE_DATETIME = 43          '[n]  วันเวลา ที่อนุมัติเครื่องจักรให้ซ่อมปรับปรุงสภาพ
Private Const CONST_AMOUNT = 44  'วงเงินการซ่อมปรับปรุงสภาพ
Private Const CONST_EQ_YY = 45  'ปีที่เริ่มใช้
Private Const CONST_ECO_LIFE_DOH = 46   'อายุการใช้งานเครื่องจักรกล
Private Const CONST_PLAN_MAJOR_ID = 47
Private Const CONST_PERIOD = 48
Private Const CONST_BUDGET_YEAR = 49
Private Const CONST_REPORT_NAME = 50
Private Const CONST_REPORT_POS = 51
Private Const CONST_REPORT_DATE = 52
Private Const CONST_PS_NAME = 53
Private Const CONST_PS_POS = 54
Private Const CONST_PS_DATE = 55
'######################## grid  ซ่อม #################################
Private Const CONST_COL_COUNT_D = 4
Private Const CONST_EQ_SYSTEM_CODE_D = 0 '[n] รหัสระบบ
Private Const CONST_REPAIR_D = 1 ' ซ่อม
Private Const CONST_EQ_SYSTEM_ID_D = 2 '[n]   ID ของ ระบบที่ซ่อม
Private Const CONST_MAJOR_ID_D = 3 '[n] ID ของ MAJOR_ID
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
      mGridIndex = RHS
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
   Set mVSP = RHS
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
   
   Dim blnFlagAll As Boolean

   printFormat = FORMAT_COMMIT
   adjustName = "0.95"
   adjustPos = "0.85"
   
   blnFlagAll = mPara("FLAG_ALL") = "A"
   
   With mVSP
'*****************เก็บค่าเก่า********************
      blnFBold = .fontBold
      lngFSize = .fontSize
      tblBorder = .TableBorder
'************************************************

      .fontSize = 12
      .TableBorder = tbNone
      .fontBold = False
      
      printData = "||||||||"
      .AddTable printFormat, "", printData, mCol
      .AddTable printFormat, "", printData, mCol
      
      printData = "|ลงชื่อ||ผู้ทำรายงาน||ลงชื่อ||ผู้รับรอง|"
      .AddTable printFormat, "", printData, mCol
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 3, 3
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 7, 7
      .currentY = beforeCurrentY
      .penStyle = psSolid
      
      commitCurrentY = .currentY
      
      'Sign
      printData = "|(|" & IIf(blnFlagAll, SignName, mPara("SIGNNAME")) & "|)|||||"
      .AddTable_MAdj printFormat, printData, mCol, "||" & adjustName & "||||||"
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 3, 3
      .currentY = beforeCurrentY
      .penStyle = psSolid
      
      printData = "|ตำแหน่ง|" & IIf(blnFlagAll, SignPos, mPara("SIGNPOS")) & "||||||"
      .AddTable_MAdj printFormat, printData, mCol, "||" & adjustPos & "||||||"
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 3, 3
      .currentY = beforeCurrentY
      .penStyle = psSolid
   
      printData = "|วันที่|" & IIf(blnFlagAll, signDate, mPara("SIGNDATE")) & "||||||"
      .AddTable printFormat, "", printData, mCol
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 3, 3
      .currentY = beforeCurrentY
      .penStyle = psSolid
      
      .currentY = commitCurrentY
      
      'Ps
      printData = "|||||(|" & IIf(blnFlagAll, psName, mPara("PSNAME")) & "|)|"
      .AddTable_MAdj printFormat, printData, mCol, "||||||" & adjustName & "||"
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 7, 7
      .currentY = beforeCurrentY
      .penStyle = psSolid
      
      printData = "|||||ตำแหน่ง|" & IIf(blnFlagAll, psPos, mPara("PSPOS")) & "||"
      .AddTable_MAdj printFormat, printData, mCol, "||||||" & adjustPos & "||"
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 7, 7
      .currentY = beforeCurrentY
      .penStyle = psSolid
   
      printData = "|||||วันที่|" & IIf(blnFlagAll, psDate, mPara("PSDATE")) & "||"
      .AddTable printFormat, "", printData, mCol
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 7, 7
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
Dim strFormat As String
Dim strprint As String
If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then   ' ในเงินทุน
   sCaption1 = gBudgetEquipType.NonGov_Desc & "ค่าเครื่องจักรกล ของกรมทางหลวง"
Else
   sCaption1 = gBudgetEquipType.Gov_Desc & "ค่าเครื่องจักรกล ของกรมทางหลวง"
End If
   sCaption2 = "แผนขอซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ"     'แผนขอซ่อมปรับปรุงสภาพเครื่องจักรและยานพาหนะ
   If mPara("FLAG_ALL") = "N" Then
      FlagBetween = True
   End If
   If FlagBetween Then
      If val(Period) > 0 Then
         sCaption3 = "ระหว่างปีงบประมาณ " & mPara("YEAR_REPORT") & " ครั้งที่ " & Period
      Else
         sCaption3 = "ระหว่างปีงบประมาณ " & mPara("YEAR_REPORT") & " ครั้งที่ " & mPara("PERIOD")
      End If
   Else
      sCaption3 = "ประจำปีงบประมาณ " & mPara("YEAR_REPORT") 'ประจำปีงบประมาณ..........
   End If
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
      .fontSize = 12                   'edit ให้เป็น 10
      .fontBold = G_FONTBOLDHEADER
      .TableBorder = tbAll
      
      sCaption = "|หมายเลข" & vbCrLf & "เครื่อง" & vbCrLf & "จักรกล|ยี่ห้อ / รุ่น|สังกัด|||เกินอายุ (ปี)|ระบบที่ซ่อม||||||||||||เดือนที่เข้าซ่อม|||||||||||||ประมาณราคาค่าซ่อม|"
      Call .StartTable
      Call .AddTable(CONST_FORMAT_TABLE, "", sCaption, mCol, , , , , , True)
      Call .AddTable(CONST_FORMAT_TABLE, "", "|||||||" & sSystem & "10|11|12|1|2|3|4|5|6|7|8|9||ค่าจ้างซ่อม|ค่าอะไหล่", mCol, , , , , False, True)
      Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
      Call .TableCell(2, tcRowSpan, 1, 2, 2, 2)
      Call .TableCell(2, tcRowSpan, 1, 3, 2, 3)
      Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
      Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)
      Call .TableCell(2, tcRowSpan, 1, 6, 2, 6)
      Call .TableCell(2, tcRowSpan, 1, 7, 2, 7)
      Call .TableCell(2, tcRowSpan, 1, 32, 2, 32)
      Call .TableCell(12, tcColSpan, 1, 8, 1, 19)
      Call .TableCell(12, tcColSpan, 1, 20, 1, 31)
      Call .TableCell(2, tcColSpan, 1, 33, 1, 34)
      Call .TableCell("ระบบที่ซ่อม", tcText, 1, 8)
      Call .TableCell("เดือนที่เข้าซ่อม", tcText, 1, 20)
      Call .TableCell("ประมาณราคาค่าซ่อม (บาท)", tcText, 1, 33)
      Call .TableCell(10, tcFontSize, 2, 8, 2, 31)
      Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 2, 34)
      Call .TableCell("เวลา ทำการ คน-วัน", tcText, 1, 32)
      Call .TableCell("ลำดับ" & vbCrLf & "ความ" & vbCrLf & "สำคัญ", tcText, 1, 1)
      Call .TableCell("มิเตอร์ (กม. /ชม.)", tcText, 1, 5)
      Call .TableCell("อายุ" & vbCrLf & "มาตร" & vbCrLf & "ฐาน", tcText, 1, 6)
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
      total_part_expense_period = 0
      total_repair_expense_period = 0
      If mPara("FLAG_ALL") = "A" Then
         ''เอาประจำปี
         FlagBetween = False
         For i = 1 To mCArray.ItemCount
            If mCArray.data(i, CONST_PERIOD) = Period Or i = 1 Then
               Period = mCArray.data(i, CONST_PERIOD)
               SignName = mCArray.data(i, CONST_REPORT_NAME)
               SignPos = mCArray.data(i, CONST_REPORT_POS)
               signDate = mCArray.data(i, CONST_REPORT_DATE)
               psName = mCArray.data(i, CONST_PS_NAME)
               psPos = mCArray.data(i, CONST_PS_POS)
               psDate = mCArray.data(i, CONST_PS_DATE)
               Call PrintDetail(i)
            Else
               FlagBetween = True
               total_part_expense_period = total_part_expense_period + total_part_expense
               total_repair_expense_period = total_repair_expense_period + total_repair_expense
               Period = mCArray.data(i, CONST_PERIOD)
               Call PrintTotal(True)
               .NewPage
               total_part_expense = 0
               total_repair_expense = 0
               Period = mCArray.data(i, CONST_PERIOD)
               SignName = mCArray.data(i, CONST_REPORT_NAME)
               SignPos = mCArray.data(i, CONST_REPORT_POS)
               signDate = mCArray.data(i, CONST_REPORT_DATE)
               psName = mCArray.data(i, CONST_PS_NAME)
               psPos = mCArray.data(i, CONST_PS_POS)
               psDate = mCArray.data(i, CONST_PS_DATE)
               Call PrintDetail(i)
               If i = mCArray.ItemCount Then
                    total_part_expense_period = total_part_expense_period + total_part_expense
                    total_repair_expense_period = total_repair_expense_period + total_repair_expense
                    Call PrintTotal(True)
               End If
            End If
         Next
      Else
         For i = 1 To mCArray.ItemCount
            If mPara("FLAG_ALL") <> "N" Then
               Call PrintDetail(i)
            Else
               If mCArray.data(i, CONST_FLAG_YEARLY) = "N" Then
                  Call PrintDetail(i)
               End If
            End If
         Next
         Call PrintTotal
      End If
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
    .MarginBottom = 1250
    .MarginLeft = 500 'G_MARGINLEFT
    .MarginRight = 500 'G_MARGINRIGHT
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

Private Sub PrintDetail(ByVal index As Long)
On Error GoTo ErrHandle

Dim sDetail As String
Dim foundpos As Long
Dim org_no As String
Dim mark_name As String
Dim EXCEED As String
Dim sSystem As String
Dim i As Long

mark_name = Replace(mCArray.data(index, CONST_EQ_MAKE_NAME_MODEL_NAME), "/", "-")
foundpos = InStr(mCArray.data(index, CONST_EXCEED), "-")
   If foundpos > 0 Then
      EXCEED = mCArray.data(index, CONST_EXCEED)
   Else
      EXCEED = "+" & mCArray.data(index, CONST_EXCEED)
   End If
   
   Call MakeAction(Trim$(mCArray.data(index, CONST_MAJOR_ID)))
   
   For i = 0 To UBound(mAllSystem)
      sSystem = sSystem & mAllSystem(i).System_Repair & "|"
   Next
   'font 10 => high 272
   mVSP.fontSize = 10
   sDetail = mCArray.data(index, CONST_EQ_ORDER) & "|" & mCArray.data(index, CONST_DOH_NO) & "|" & mark_name
   sDetail = sDetail & "|" & mCArray.data(index, CONST_OWNER_ORG_CODE_SCODE) & "|" & mCArray.data(index, CONST_METER) & "|" & mCArray.data(index, CONST_ECO_LIFE_DOH) & "|" & EXCEED
   sDetail = sDetail & "|" & sSystem & mCArray.data(index, CONST_MONTH10) & "|" & mCArray.data(index, CONST_MONTH11)
   sDetail = sDetail & "|" & mCArray.data(index, CONST_MONTH12) & "|" & mCArray.data(index, CONST_MONTH1) & "|" & mCArray.data(index, CONST_MONTH2)
   sDetail = sDetail & "|" & mCArray.data(index, CONST_MONTH3) & "|" & mCArray.data(index, CONST_MONTH4) & "|" & mCArray.data(index, CONST_MONTH5)
   sDetail = sDetail & "|" & mCArray.data(index, CONST_MONTH6) & "|" & mCArray.data(index, CONST_MONTH7) & "|" & mCArray.data(index, CONST_MONTH8)
   sDetail = sDetail & "|" & mCArray.data(index, CONST_MONTH9) & "|" & mCArray.data(index, CONST_EFFORT) & "|" & mCArray.data(index, CONST_EST_REPAIR_EXPENSE) & "|" & mCArray.data(index, CONST_EST_PART_EXPENSE)
   
   total_part_expense = total_part_expense + val(Format_Number(mCArray.data(index, CONST_EST_PART_EXPENSE), 2, False))
   total_repair_expense = total_repair_expense + val(Format_Number(mCArray.data(index, CONST_EST_REPAIR_EXPENSE), 2, False))
   Dim HeightPrntCommit As Double
   Dim HeightDetail As Double
   HeightPrntCommit = 0
   HeightDetail = 0
   HeightPrntCommit = GetCommitTextHeight(12, False)
   CalTextHeight CONST_FORMAT_DETAIL, sDetail, HeightDetail

   If index = mCArray.ItemCount Then
      If mVSP.currentY + HeightDetail + HeightPrntCommit + GetTotalTextHeight(mPara("FLAG_ALL") = "A") > mVSP.PageHeightBeforeNewPage Then
          mVSP.NewPage
      End If
   Else
      If mVSP.currentY + HeightDetail + HeightPrntCommit > mVSP.PageHeightBeforeNewPage Then
          mVSP.NewPage
      End If
   End If
'25|^45|<45|^26|^30|^22|^20|^15|^15|^15|^15|^15|^15|^15|^15|^17|^15|^15|^15|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^12|^25|>38|>38
   Call mVSP.AddTable_MAdj(CONST_FORMAT_DETAIL, sDetail, mCol, "||||||||||||||||||||||||||||||||0.95|0.95")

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

Private Sub PrintTotal(Optional ByVal isPeriod As Boolean = False)
On Error GoTo ErrHandle
Dim y1 As Long
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim totalall As Double
Dim textcommit As String
Dim space As String

'*****************เก็บค่าเก่า********************
      blnFBold = mVSP.fontBold
      lngFSize = mVSP.fontSize
      tblBorder = mVSP.TableBorder
'************************************************
      space = "................................................."
      If isPeriod Then
        totalall = total_part_expense_period + total_repair_expense_period
      Else
        totalall = total_part_expense + total_repair_expense
      End If
      
      mVSP.TextAlign = taRightMiddle
      mVSP.fontBold = False
      mVSP.fontSize = 10
      mVSP.StartTable
      Call mVSP.AddTable(CONST_FORMAT_TOTAL, "", "รวม|" & Format_Number(str(total_repair_expense)) & "|" & Format_Number(str(total_part_expense)), mCol, , , , 3175, False, True)
      Call mVSP.AddTable(CONST_FORMAT_TOTAL, "", "รวมทั้งหมด||", mCol, , , , 3175, False, True)
      Call mVSP.TableCell(2, tcColSpan, 2, 2, 2, 3)
      Call mVSP.TableCell(Format_Number(str(totalall)), tcText, 2, 2)
      Call mVSP.TableCell(True, tcFontBold, 1, 1, 2, 1)
      Call mVSP.TableCell(12, tcFontSize, 1, 1, 2, 1)
      mVSP.EndTable
'*****************คืนค่าเก่า********************
      mVSP.fontBold = blnFBold
      mVSP.fontSize = lngFSize
      mVSP.TableBorder = tblBorder
'************************************************
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub

Private Function GetCommitTextHeight(ByVal fontSize As Integer, ByVal fontBold As Boolean) As Double
On Error GoTo ErrHandle
   Dim tmpFontSize As Integer
   Dim tmpFontBold As Boolean
   Dim blnFlagAll As Boolean
   
   Dim textHeight As Double
   Dim printData As String
   Dim printFormat As String
   
   printFormat = FORMAT_COMMIT
   blnFlagAll = mPara("FLAG_ALL") = "A"

   tmpFontSize = mVSP.fontSize
   tmpFontBold = mVSP.fontBold
   mVSP.fontSize = fontSize
   mVSP.fontBold = fontBold
   
   textHeight = 0

   printData = "||||||||"
   CalTextHeight printFormat, printData, textHeight
   CalTextHeight printFormat, printData, textHeight
   
   printData = "|ลงชื่อ||ผู้ทำรายงาน||ลงชื่อ||ผู้รับรอง|"
   CalTextHeight printFormat, printData, textHeight

   printData = "|(|" & IIf(blnFlagAll, SignName, mPara("SIGNNAME")) & "|)||(|" & IIf(blnFlagAll, psName, mPara("PSNAME")) & "|)|"
   CalTextHeight printFormat, printData, textHeight, , "||0.95||||0.95||"
   
   printData = "|ตำแหน่ง|" & IIf(blnFlagAll, SignPos, mPara("SIGNPOS")) & "|||ตำแหน่ง|" & IIf(blnFlagAll, psPos, mPara("PSPOS")) & "||"
   CalTextHeight printFormat, printData, textHeight, , "||0.85||||0.85||"
   
   printData = "|วันที่|" & IIf(blnFlagAll, signDate, mPara("SIGNDATE")) & "|||วันที่|" & IIf(blnFlagAll, psDate, mPara("PSDATE")) & "||"
   CalTextHeight printFormat, printData, textHeight
   
   mVSP.fontSize = tmpFontSize
   mVSP.fontBold = tmpFontBold
   
   GetCommitTextHeight = textHeight
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCommitTextHeight")
   err.Raise gErrhandler.LastErrNo, "GetCommitTextHeight", gErrhandler.LastErrMsg
End Function

Private Function GetTotalTextHeight(Optional ByVal isPeriod As Boolean = False) As Double
On Error GoTo ErrHandle
   Dim formatPrnt, textCal As String
   Dim textHeight As Double
   Dim totPart, totRepair, totAll As Double
   Dim i As Integer
   Dim tmpFontSize As Integer
   Dim tmpFontBold As Boolean
   
   formatPrnt = CONST_FORMAT_TOTAL
   textHeight = 0
   tmpFontSize = mVSP.fontSize
   tmpFontBold = mVSP.fontBold
   mVSP.fontSize = 10
   mVSP.fontBold = False
   
   If isPeriod Then
      totPart = total_part_expense
      totRepair = total_repair_expense
   Else
      For i = 1 To mCArray.ItemCount
         totPart = totPart + val(UnFormat_Number(mCArray.data(i, CONST_EST_PART_EXPENSE)))
         totRepair = totRepair + val(UnFormat_Number(mCArray.data(i, CONST_EST_REPAIR_EXPENSE)))
      Next
   End If
   
   totAll = totPart + totRepair
   
   textCal = "รวม|" & Format_Number(str(totRepair)) & "|" & Format_Number(str(totPart))
   CalTextHeight formatPrnt, textCal, textHeight, 3175
   
   textCal = "รวมทั้งหมด|" & totAll & "|"
   CalTextHeight formatPrnt, textCal, textHeight, 3175
   
   mVSP.fontSize = tmpFontSize
   mVSP.fontBold = tmpFontBold

   GetTotalTextHeight = textHeight
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetTotalTextHeight")
   err.Raise gErrhandler.LastErrNo, "GetTotalTextHeight", gErrhandler.LastErrMsg
End Function

Private Sub CalTextHeight(ByVal textFormat As String, ByVal textCal As String, ByRef textHeight As Double, Optional ByVal width As Long = 0, Optional ByVal adjust As String = "")
On Error GoTo ErrHandle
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
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalTextHeight")
   err.Raise gErrhandler.LastErrNo, "CalTextHeight", gErrhandler.LastErrMsg
End Sub
    
    
