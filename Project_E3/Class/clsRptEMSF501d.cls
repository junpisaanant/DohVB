VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF501d"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSF501d"
Private Const SCREEN_ID As String = "EMSF501d"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
Private CountItemPrint As Long
Private Const HighFont10 = 272
Private HighPrintCommit As Double
Private Period As String
Private SignName As String
Private SignPos As String
Private signDate As String
Private psName As String
Private psPos As String
Private psDate As String
Private recordPerPage As Long
Private OrgName As String
Private orgSCode As String
Private budgetYear As String

'                                            1   2   3   4   5   6   7   8   9  10  11  12  13  14  15  16  17  18  19  20
Private Const CONST_FORMAT_HEADER_TABLE = "^4|^7|^4|^6|^6|^6|^6|^6|^6|^6|^6|^4|^4|^4|^4|^4|^4|^4|^4|^5" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL1 = "     ^4|^7|^4|^6|^6|^6|>6|>6|>6|>6|>6|^4|>4|^4|>4|^4|>4|^4|>4|<5" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL2 = "     ^4|<96" & VSP_NEW_LINE
Private FlagBetween As Boolean
Private Type TYPE_PLAN
   BUDGET_YEAR As String
   ORG_ID As String
   ORG_CODE_SCODE As String
   ORG_NAME As String
   EQ_ORDER As String
   DOH_NO As String
   OWNER_ORG_CODE_SCODE As String
   METER As String
   OUT_METER_T As String
   OUT_METER_D As String
   OUT_REPAIR_DATE As String
   MAJOR_EXPENSE As String
   EXP1 As String
   EXP2 As String
   EXP3 As String
   EXP4 As String
   UTIL1 As String
   UTIL2 As String
   UTIL3 As String
   UTIL4 As String
   PERCENT_R1 As String
   PERCENT_R2 As String
   PERCENT_R3 As String
   PERCENT_R4 As String
   EQ_STATUS_NAME As String
   REMARK_REQ As String
   Period As String
   REPORT_NAME As String
   REPORT_POS As String
   REPORT_DATE As String
   PS_NAME As String
   PS_POS As String
   PS_Date As String
   ROW_COUNT As Long
End Type
Private mReport As TYPE_PLAN
Private Const CONST_COL_COUNT = 35
Private Const CONST_PLAN_MAJOR_ID = 1           'ID ของแผนซ่อมปรับปรุงสภาพ Number(9)
Private Const CONST_BUDGET_YEAR = 2             'ประจำปีงบประมาณ   VarChar2(4)
Private Const CONST_ORG_ID = 3                  'ID ของหน่วยงาน Number(9)
Private Const CONST_ORG_CODE_SCODE = 4          'รหัส หน่วยงาน  Char(5)
Private Const CONST_ORG_NAME = 5                'หน่วยงาน Char(100)
Private Const CONST_EQ_ORDER = 6                '[n] ความสำคัญในการซ่อมปรับปรุงสภาพ  Number(9)
Private Const CONST_DOH_NO = 7                  '[n]   หมายเลขเครื่องจักรกล VarChar2(9)
Private Const CONST_OWNER_ORG_CODE_SCODE = 8          '[n] รหัสหน่วยงานสกัด  Char(5)
Private Const CONST_METER = 9                   '[n] มิเตอร์  Number(9)
Private Const CONST_OUT_METER_T = 10            '[n] ซ่อมปรับปรุงสภาพ   มิเตอร์สะสมแล้วเสร็จ  Number(9)
Private Const CONST_OUT_METER_D = 11            '[n] ซ่อมปรับปรุงสภาพ   มิเตอร์หน้าปัดแล้วเสร็จ  Number(9)
Private Const CONST_OUT_REPAIR_DATE = 12        '[n]   ซ่อมปรับปรุงสภาพ   วันที่แล้วเสร็จ Date
Private Const CONST_MAJOR_EXPENSE = 13          '[n] ซ่อมปรับปรุงสภาพ   ค่าอะไหล่ + ค่าจ้าง   Number(9)
Private Const CONST_EXP1 = 14                   '[n]  ค่าซ่อม   BUDGET_YEAR1  CHAR(4)
Private Const CONST_EXP2 = 15                   '[n]  ค่าซ่อม   BUDGET_YEAR2  CHAR(4)
Private Const CONST_EXP3 = 16                   '[n]  ค่าซ่อม   BUDGET_YEAR3  CHAR(4)
Private Const CONST_EXP4 = 17                   '[n]  ค่าซ่อม   BUDGET_YEAR4  CHAR(4)
Private Const CONST_UTIL1 = 18                  '[n] Utilization   BUDGET_YEAR1 CHAR(4)
Private Const CONST_UTIL2 = 19                  '[n] Utilization   BUDGET_YEAR2 CHAR(4)
Private Const CONST_UTIL3 = 20                  '[n] Utilization   BUDGET_YEAR3 CHAR(4)
Private Const CONST_UTIL4 = 21                  '[n] Utilization   BUDGET_YEAR4 CHAR(4)
Private Const CONST_PERCENT_R1 = 22             '[n]  PERCENT_R   BUDGET_YEAR1   CHAR(4)
Private Const CONST_PERCENT_R2 = 23             '[n]  PERCENT_R   BUDGET_YEAR2   CHAR(4)
Private Const CONST_PERCENT_R3 = 24             '[n]  PERCENT_R   BUDGET_YEAR3   CHAR(4)
Private Const CONST_PERCENT_R4 = 25             '[n]  PERCENT_R   BUDGET_YEAR4   CHAR(4)
Private Const CONST_EQ_STATUS_NAME = 26
Private Const CONST_REMARK_REQ = 27             '[n]  เหตุผลเพิ่มเติม   CHAR(100)
Private Const CONST_PERIOD = 28
Private Const CONST_REPORT_NAME = 29
Private Const CONST_REPORT_POS = 30
Private Const CONST_REPORT_DATE = 31
Private Const CONST_PS_NAME = 32
Private Const CONST_PS_POS = 33
Private Const CONST_PS_DATE = 34
Private Const CONST_ROW_COUNT = 35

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

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_CGridArray")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_CGridArray", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
On Error GoTo ErrHandle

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
   
   Select Case mPara("FORM")
      Case "EMSS501"
         Call PrintCommit
      Case "EMSS503"
         
      Case "REPORT"
      
   End Select
   
   recordPerPage = 0
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   If mVSP.CurrentPage > 1 Then
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If
   
   Call PrintHeaderReport(OrgName, orgSCode, budgetYear)
   Call PrintHeaderTable
   
   If mVSP.CurrentPage > 1 Then
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub SET_FormatPage()
On Error GoTo ErrHandle

With mVSP

   .MarginTop = G_MARGINTOP
   .MarginBottom = 500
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

Private Sub PrintHeaderReport(ByVal OrgName As String, ByVal OrgCode As String, ByVal year As String)
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption As String, sCaption2 As String
Dim Format As String
Dim curX As Long, curY As Long
Dim StartCurX As Long, StartCurY As Long
Dim strFormat As String
Dim strprint As String
   OrgCode = Replace(Trim$(OrgCode), " ", "-")
   sCaption = "ศูนย์เครื่องจักรกล " & OrgName '& " (" & orgcode & ") "
   
   If mPara("FLAG_ALL") = "A" Then
   
   ElseIf mPara("FLAG_ALL") = "N" Then
      FlagBetween = True
   End If
   
   Select Case mPara("FORM")
      Case "EMSS501"
         If FlagBetween Then
            If val(Period) > 0 Then
               sCaption2 = "รายละเอียดประกอบแผนซ่อมปรับปรุงสภาพเครื่องจักรกล/ยานพาหนะ ระหว่างปีงบประมาณ " & year & " ครั้งที่ " & Period
            Else
               sCaption2 = "รายละเอียดประกอบแผนซ่อมปรับปรุงสภาพเครื่องจักรกล/ยานพาหนะ ระหว่างปีงบประมาณ " & year & " ครั้งที่ " & mPara("PERIOD")
            End If
         Else
            sCaption2 = "รายละเอียดประกอบแผนซ่อมปรับปรุงสภาพเครื่องจักรกล/ยานพาหนะ ปีงบประมาณ " & year
         End If
         
      Case "EMSS503"
         If FlagBetween Then
               sCaption2 = "รายละเอียดการอนุมัติซ่อมปรับปรุงสภาพเครื่องจักรกล/ยานพาหนะ ระหว่างปีงบประมาณ " & mPara("YEAR_REPORT") & " ครั้งที่ " & mPara("PERIOD")
         Else
            sCaption2 = "รายละเอียดการอนุมัติซ่อมปรับปรุงสภาพเครื่องจักรกล/ยานพาหนะ ปีงบประมาณ " & mPara("YEAR_REPORT")
         End If
         
      Case "REPORT"
         sCaption2 = "รายละเอียดประกอบการอนุมัติซ่อมปรับปรุงสภาพเครื่องจักรกล/ยานพาหนะ"
   
   End Select
   
   Format = "^50|^50" & VSP_NEW_LINE
   StartCurX = 752
   StartCurY = 720
   With mVSP
'*******************************เก็บค่า*********************
   lngFSize = .fontSize
   blnFBold = .fontBold
   tblBorder = .TableBorder
   curX = .currentX
   curY = .currentY
'***********************************************************
      .FontName = G_FONTNAMETOP
      .fontBold = G_FONTBOLDTOP  'true
      .fontSize = G_FONTSIZETOP  '16
      .TableBorder = tbNone
      .currentX = StartCurX   'กำหนดจุดเริ่มต้น x
      .currentY = StartCurY

      .StartTable
      strFormat = "<10|^80|>10" & VSP_NEW_LINE
      strprint = "|" & sCaption2 & "|" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      .EndTable
      
      .fontBold = G_FONTBOLDTOP  'true
      .fontSize = G_FONTSIZETOP  '16
      
      .StartTable
      strFormat = "<20|^60|>20" & VSP_NEW_LINE
      
      Select Case mPara("FORM")
         Case "EMSS501"
            strprint = "|" & sCaption & "|วันที่พิมพ์ " & mPara("DATE_TIME") & VSP_NEW_LINE
         Case "EMSS503"
            strprint = "||วันที่พิมพ์ " & mPara("DATE_TIME") & VSP_NEW_LINE
         Case "REPORT"
            strprint = "||วันที่พิมพ์ " & mPara("DATE_TIME") & VSP_NEW_LINE
            
      End Select
      
      Call .AddTable(strFormat, "", strprint, mCol)
      Call .TableCell(12, tcFontSize, 1, 3)
      Call .TableCell(False, tcFontBold, 1, 3)
      .EndTable
      
      If mPara("FORM") = "REPORT" Then
         .fontBold = G_FONTBOLDDETAIL
         .fontSize = G_FONTSIZEDETAIL
         
         strFormat = "<100|^0" & VSP_NEW_LINE
         strprint = "เงื่อนไข : "
         strprint = strprint & "ปีงบประมาณ " & mPara("YEAR_REPORT")
         If Len(mPara("F_EQ_TYPE_CODE")) <> 0 And Len(mPara("T_EQ_TYPE_CODE")) <> 0 Then
            strprint = strprint & ", รหัสประเภทเครื่องจักรกล จาก" & mPara("F_EQ_TYPE_CODE") & " ถึง " & mPara("T_EQ_TYPE_CODE")
         ElseIf Len(mPara("F_EQ_TYPE_CODE")) <> 0 Then
            strprint = strprint & ", รหัสประเภทเครื่องจักรกล " & mPara("F_EQ_TYPE_CODE")
         End If
         
         If Len(mPara("F_ORG_CODE")) <> 0 And Len(mPara("T_ORG_CODE")) <> 0 Then
            strprint = strprint & ", ศูนย์เครื่องจักรกลผู้จัดทำแผน จาก " & Format_Org(mPara("F_ORG_CODE")) & " ถึง " & Format_Org(mPara("T_ORG_CODE"))
         ElseIf Len(mPara("F_ORG_CODE")) <> 0 Then
            strprint = strprint & ", ศูนย์เครื่องจักรกลผู้จัดทำแผน " & Format_Org(mPara("F_ORG_CODE"))
         End If
         
         If Len(mPara("STATUS")) <> 0 Then
            strprint = strprint & ", สถานะ " & DecodePlanRepairEqStatus(mPara("STATUS"))
         End If
         
         strprint = strprint & "|" & VSP_NEW_LINE
         
         Call .AddTable(strFormat, "", strprint, mCol)
      End If
      
'***************************คืนค่า*****************************
     .fontSize = lngFSize
     .fontBold = blnFBold
     .TableBorder = tblBorder
     .currentX = curX
     .currentY = curY
'**************************************************************
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub
Private Sub PrintHeaderTable()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption As String
Dim sCaption2 As String
Dim sCaption3 As String
Dim YEAR1 As String
Dim YEAR2 As String
Dim YEAR3 As String
Dim YEAR4 As String
Dim StartCurX As Long
Dim StartCurY As Long
   StartCurX = 824
   StartCurY = 2028
   
   YEAR1 = str(val(mPara("YEAR_REPORT")) - 3)
   YEAR2 = str(val(mPara("YEAR_REPORT")) - 2)
   YEAR3 = str(val(mPara("YEAR_REPORT")) - 1)
   YEAR4 = mPara("YEAR_REPORT")
   
   sCaption = "|หมายเลข  เครื่องจักรกล|สังกัด|มิเตอร์" & vbCrLf & "ปัจจุบัน" & vbCrLf & "(กม./ชม.)||||||||||||||||สถานะ" & vbCrLf & "เครื่อง" & vbCrLf & "จักรกล"
   sCaption2 = "||||มิเตอร์" & vbCrLf & "แล้วเสร็จ" & vbCrLf & "(กม./ชม.)|ว/ด/ป" & vbCrLf & "แล้วเสร็จ|ค่าอะไหล่" & vbCrLf & "+ค่าจ้าง" & vbCrLf & "(บาท)|" & YEAR1 & "|" & YEAR2
   sCaption2 = sCaption2 & "|" & YEAR3 & "||" & YEAR1 & "||" & YEAR2 & "||" & YEAR3 & "||||" '& YEAR4 & "(ถึงปัจจุบัน)" & "|"
   sCaption3 = "|||||||||||UTIL|%เสีย|UTIL|%เสีย|UTIL|%เสีย|UTIL|%เสีย|"
   With mVSP
   
'*******************************เก็บค่า*********************
   lngFSize = .fontSize
   blnFBold = .fontBold
   tblBorder = .TableBorder
'***********************************************************

   .fontSize = 12
   .fontBold = False
   .TableBorder = tbAll
   .FontName = G_FONTNAMETOP
   .TextAlign = taLeftMiddle
   .StartTable
   
   .currentX = StartCurX
   .currentY = StartCurY
   
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, "", sCaption, mCol, , , , , , True)
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, "", sCaption2, mCol, , , , , , True)
   Call .AddTable(CONST_FORMAT_HEADER_TABLE, "", sCaption3, mCol, , , , , , True)
   
   Call .TableCell(3, tcRowSpan, 1, 1, 3, 1)
   Call .TableCell(3, tcRowSpan, 1, 2, 3, 2)
   Call .TableCell(3, tcRowSpan, 1, 3, 3, 3)
   Call .TableCell(3, tcRowSpan, 1, 4, 3, 4)
   
   Call .TableCell(2, tcRowSpan, 2, 5, 3, 5)
   Call .TableCell(2, tcRowSpan, 2, 6, 3, 6)
   Call .TableCell(2, tcRowSpan, 2, 7, 3, 7)
   Call .TableCell(2, tcRowSpan, 2, 8, 3, 8)
   Call .TableCell(2, tcRowSpan, 2, 9, 3, 9)
   Call .TableCell(2, tcRowSpan, 2, 10, 3, 10)
   Call .TableCell(2, tcRowSpan, 2, 11, 3, 11)
   
   Call .TableCell(3, tcColSpan, 1, 5, 1, 7)
   Call .TableCell(4, tcColSpan, 1, 8, 1, 11)
   Call .TableCell(8, tcColSpan, 1, 12, 1, 19)
   
   Call .TableCell(2, tcColSpan, 2, 12, 2, 13)
   Call .TableCell(2, tcColSpan, 2, 14, 2, 15)
   Call .TableCell(2, tcColSpan, 2, 16, 2, 17)
   Call .TableCell(2, tcColSpan, 2, 18, 2, 19)
   
   Call .TableCell(3, tcRowSpan, 1, 20, 3, 20)
   
   Call .TableCell("ซ่อมปรับปรุงสภาพครั้งสุดท้าย", tcText, 1, 5)
   Call .TableCell("ค่าอะไหล่+ค่าจ้าง", tcText, 1, 8)
   Call .TableCell("UTILIZATION และ % จอดเสีย", tcText, 1, 12)
   Call .TableCell(YEAR4 & "   (ถึงปัจจุบัน)", tcText, 2, 11)
   Call .TableCell(YEAR4 & "   (ถึงปัจจุบัน)", tcText, 2, 18)
   
   Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 3, 20)
   
   Call .TableCell("ลำดับ" & vbCrLf & "ความ" & vbCrLf & "สำคัญ", tcText, 1, 1)
   'Call .TableCell("สถานะ" & vbCrLf & "เครื่อง" & vbCrLf & "จักรกล", tcText, 1, 20)
   .EndTable

'***************************คืนค่า*****************************
     .fontSize = lngFSize
     .fontBold = blnFBold
     .TableBorder = tblBorder
'**************************************************************
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

Private Sub PrintCommit()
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
   
   printFormat = "<30|<30|<30" & VSP_NEW_LINE
   adjustName = "0.95"
   adjustPos = "0.85"
   
   blnFlagAll = mPara("FLAG_ALL") = "A"
   
   With mVSP
'*******************************เก็บค่า*********************
      lngFSize = .fontSize
      blnFBold = .fontBold
      tblBorder = .TableBorder
'***********************************************************

      .fontSize = 14
      .TableBorder = tbNone
      .fontBold = False

      .AddTable printFormat, "", "||", mCol
      .AddTable printFormat, "", "|" & "รับรองว่าข้อมูลข้างต้นเป็นข้อมูลที่ถูกต้องตามความจริง" & "|", mCol
      .AddTable printFormat, "", "||", mCol
   
      printFormat = "12|>6|^18|<8|6|>6|^18|<6|20" & VSP_NEW_LINE
      
      printData = "|ลงชื่อ||ผู้ทำรายงาน||ลงชื่อ||ผู้รับรอง|"
      .AddTable printFormat, "", printData, mCol
      .penStyle = psDot
      beforeCurrentY = .currentY
      .currentY = .currentY - 85
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 3, 3
      DrawLineHorizonSpecial mVSP, mCol(), printFormat, 7, 7
      mVSP.currentY = beforeCurrentY
      mVSP.penStyle = psSolid
      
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
      
'***************************คืนค่า*****************************
     .fontSize = lngFSize
     .fontBold = blnFBold
     .TableBorder = tblBorder
'**************************************************************
   End With
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCommit")
   err.Raise gErrhandler.LastErrNo, "PrintCommit", gErrhandler.LastErrMsg
End Sub

Private Function Preview_Report(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim start As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim mServiceName As String
Dim blnEOF As Boolean
Dim OrgCode As String
Dim OrgSubCode As String
Dim in_BUDGET_YEAR1 As String
Dim in_BUDGET_YEAR2 As String
Dim in_BUDGET_YEAR3 As String
Dim in_BUDGET_YEAR4 As String
Dim in_ORG_ID As String
Dim in_FLAG_YEARLY As String
Dim in_PERIOD As String
Dim out_row_count   As String 'จำนวน Record   Number(5)
Dim out_COL_COUNT   As String 'จำนวน Column   Number(5)
Dim out_PLAN_MAJOR_ID  As String 'ID ของแผนซ่อมปรับปรุงสภาพ Number(9)
Dim out_BUDGET_YEAR As String 'ประจำปีงบประมาณ   VarChar2(4)
Dim out_ORG_ID   As String 'ID ของหน่วยงาน Number(9)
Dim out_ORG_CODE_SCODE As String 'รหัส หน่วยงาน  Char(5)
Dim out_ORG_NAME As String 'หน่วยงาน Char(100)
Dim out_EQ_ORDER As String '[n] ความสำคัญในการซ่อมปรับปรุงสภาพ  Number(9)
Dim out_doh_no As String '[n]   หมายเลขเครื่องจักรกล VarChar2(9)
Dim out_owner_org_code_scode As String '[n] รหัสหน่วยงานสกัด  Char(5)
Dim out_METER As String '[n] มิเตอร์  Number(9)
Dim out_OUT_METER_T As String '[n] ซ่อมปรับปรุงสภาพ   มิเตอร์สะสมแล้วเสร็จ  Number(9)
Dim out_OUT_METER_D As String '[n] ซ่อมปรับปรุงสภาพ   มิเตอร์หน้าปัดแล้วเสร็จ  Number(9)
Dim out_OUT_REPAIR_DATE As String '[n]   ซ่อมปรับปรุงสภาพ   วันที่แล้วเสร็จ Date
Dim out_MAJOR_EXPENSE As String '[n] ซ่อมปรับปรุงสภาพ   ค่าอะไหล่ + ค่าจ้าง   Number(9)
Dim out_EXP1 As String '[n]  ค่าซ่อม   BUDGET_YEAR1  CHAR(4)
Dim out_EXP2 As String '[n]  ค่าซ่อม   BUDGET_YEAR2  CHAR(4)
Dim out_EXP3 As String '[n]  ค่าซ่อม   BUDGET_YEAR3  CHAR(4)
Dim out_EXP4 As String '[n]  ค่าซ่อม   BUDGET_YEAR4  CHAR(4)
Dim out_UTIL1 As String '[n] Utilization   BUDGET_YEAR1 CHAR(4)
Dim out_UTIL2 As String '[n] Utilization   BUDGET_YEAR2 CHAR(4)
Dim out_UTIL3 As String '[n] Utilization   BUDGET_YEAR3 CHAR(4)
Dim out_UTIL4 As String '[n] Utilization   BUDGET_YEAR4 CHAR(4)
Dim out_PERCENT_R1 As String '[n]  PERCENT_R   BUDGET_YEAR1   CHAR(4)
Dim out_PERCENT_R2 As String '[n]  PERCENT_R   BUDGET_YEAR2   CHAR(4)
Dim out_PERCENT_R3 As String '[n]  PERCENT_R   BUDGET_YEAR3   CHAR(4)
Dim out_PERCENT_R4 As String '[n]  PERCENT_R   BUDGET_YEAR4   CHAR(4)
Dim out_REMARK_REQ As String '[n]  เหตุผลเพิ่มเติม   CHAR(100)
Dim lng_PLAN_MAJOR_ID  As Long
Dim lng_BUDGET_YEAR As Long
Dim lng_ORG_ID   As Long
Dim lng_ORG_CODE_SCODE As Long
Dim lng_ORG_NAME As Long
Dim lng_EQ_ORDER As Long
Dim lng_doh_no As Long
Dim lng_owner_org_code_scode As Long
Dim lng_METER As Long
Dim lng_OUT_METER_T As Long
Dim lng_OUT_METER_D As Long
Dim lng_OUT_REPAIR_DATE As Long
Dim lng_MAJOR_EXPENSE As Long
Dim lng_EXP1 As Long
Dim lng_EXP2 As Long
Dim lng_EXP3 As Long
Dim lng_EXP4 As Long
Dim lng_UTIL1 As Long
Dim lng_UTIL2 As Long
Dim lng_UTIL3 As Long
Dim lng_UTIL4 As Long
Dim lng_PERCENT_R1 As Long
Dim lng_PERCENT_R2 As Long
Dim lng_PERCENT_R3 As Long
Dim lng_PERCENT_R4 As Long
Dim lng_REMARK_REQ As Long

Dim out_Period As String
Dim out_report_name As String
Dim out_report_Pos As String
Dim out_report_Date As String
Dim out_ps_name As String
Dim out_ps_Pos As String
Dim out_ps_Date As String

Dim lng_Period As Long
Dim lng_report_name As Long
Dim lng_report_Pos As Long
Dim lng_report_Date As Long
Dim lng_ps_name As Long
Dim lng_ps_Pos As Long
Dim lng_ps_Date As Long

Dim out_EQ_STATUS_NAME As String
Dim lng_EQ_STATUS_NAME As Long

If Trim$(mPara("FLAG_ALL")) = "A" Then
   FlagBetween = False
   lng_PLAN_MAJOR_ID = 1
   lng_BUDGET_YEAR = 1
   lng_ORG_ID = 1
   lng_ORG_CODE_SCODE = 1
   lng_ORG_NAME = 1
   lng_EQ_ORDER = 1
   lng_doh_no = 1
   lng_owner_org_code_scode = 1
   lng_METER = 1
   lng_OUT_METER_T = 1
   lng_OUT_METER_D = 1
   lng_OUT_REPAIR_DATE = 1
   lng_MAJOR_EXPENSE = 1
   lng_EXP1 = 1
   lng_EXP2 = 1
   lng_EXP3 = 1
   lng_EXP4 = 1
   lng_UTIL1 = 1
   lng_UTIL2 = 1
   lng_UTIL3 = 1
   lng_UTIL4 = 1
   lng_PERCENT_R1 = 1
   lng_PERCENT_R2 = 1
   lng_PERCENT_R3 = 1
   lng_PERCENT_R4 = 1
   
   lng_EQ_STATUS_NAME = 1
   
   lng_REMARK_REQ = 1
   
   lng_Period = 1
   lng_report_name = 1
   lng_report_Pos = 1
   lng_report_Date = 1
   lng_ps_name = 1
   lng_ps_Pos = 1
   lng_ps_Date = 1

   Preview_Report = False
   in_BUDGET_YEAR1 = Trim$(str(val(mPara("YEAR_REPORT")) - 3))
   in_BUDGET_YEAR2 = Trim$(str(val(mPara("YEAR_REPORT")) - 2))
   in_BUDGET_YEAR3 = Trim$(str(val(mPara("YEAR_REPORT")) - 1))
   in_BUDGET_YEAR4 = Trim$(str(val(mPara("YEAR_REPORT")) - 0))
   in_ORG_ID = Trim$(mPara("ORG_ID"))
   in_FLAG_YEARLY = "Y"
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR1", in_BUDGET_YEAR1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR2", in_BUDGET_YEAR2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR3", in_BUDGET_YEAR3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR4", in_BUDGET_YEAR4) Then GoTo BEFORE_EXIT
   
   
   Select Case mPara("FORM")
      Case "EMSS501"
         If Not SASDAddVar(gSASc, pSASD, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "FLAG_YEARLY", in_FLAG_YEARLY) Then GoTo BEFORE_EXIT
         mServiceName = "E5_RepEMSF502"
         
      Case "EMSS503"
         If Not SASDAddVar(gSASc, pSASD, "PLAN_APPR_ID", mPara("PLAN_APPR_ID")) Then GoTo BEFORE_EXIT
         mServiceName = "E5_RepEMSF503"
         
      Case "REPORT"
         If Not SASDAddVar(gSASc, pSASD, "F_ORG_CODE", mPara("F_ORG_CODE")) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "T_ORG_CODE", mPara("T_ORG_CODE")) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "F_EQ_TYPE_CODE", mPara("F_EQ_TYPE_CODE")) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "T_EQ_TYPE_CODE", mPara("T_EQ_TYPE_CODE")) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "STATUS", mPara("STATUS")) Then GoTo BEFORE_EXIT
         mServiceName = "E5_RepEMSR512"
         
      Case Else
         GoTo BEFORE_EXIT
   End Select
   
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   out_row_count = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   out_COL_COUNT = SASDGetValue(gSASc, rcode, "COL_COUNT")
   
   out_Period = SASDGetValue(gSASc, rcode, "PERIOD")
   out_report_name = SASDGetValue(gSASc, rcode, "REPORT_NAME")
   out_report_Date = SASDGetValue(gSASc, rcode, "REPORT_DATE")
   out_report_Pos = SASDGetValue(gSASc, rcode, "REPORT_POS")
   out_ps_name = SASDGetValue(gSASc, rcode, "PS_NAME")
   out_ps_Pos = SASDGetValue(gSASc, rcode, "PS_POS")
   out_ps_Date = SASDGetValue(gSASc, rcode, "PS_DATE")

   out_PLAN_MAJOR_ID = SASDGetValue(gSASc, rcode, "PLAN_MAJOR_ID")
   out_BUDGET_YEAR = SASDGetValue(gSASc, rcode, "BUDGET_YEAR")
   out_ORG_ID = SASDGetValue(gSASc, rcode, "ORG_ID")
   out_ORG_CODE_SCODE = SASDGetValue(gSASc, rcode, "ORG_CODE_SCODE")
   out_ORG_NAME = SASDGetValue(gSASc, rcode, "ORG_NAME")
   out_EQ_ORDER = SASDGetValue(gSASc, rcode, "EQ_ORDER")
   out_doh_no = SASDGetValue(gSASc, rcode, "DOH_NO")
   out_owner_org_code_scode = SASDGetValue(gSASc, rcode, "OWNER_ORG_CODE_SCODE")
   out_METER = SASDGetValue(gSASc, rcode, "METER")
   out_OUT_METER_T = SASDGetValue(gSASc, rcode, "OUT_METER_T")
   out_OUT_METER_D = SASDGetValue(gSASc, rcode, "OUT_METER_D")
   out_OUT_REPAIR_DATE = SASDGetValue(gSASc, rcode, "OUT_REPAIR_DATE")
   out_MAJOR_EXPENSE = SASDGetValue(gSASc, rcode, "MAJOR_EXPENSE")
   out_EXP1 = SASDGetValue(gSASc, rcode, "EXP1")
   out_EXP2 = SASDGetValue(gSASc, rcode, "EXP2")
   out_EXP3 = SASDGetValue(gSASc, rcode, "EXP3")
   out_EXP4 = SASDGetValue(gSASc, rcode, "EXP4")
   out_UTIL1 = SASDGetValue(gSASc, rcode, "UTIL1")
   out_UTIL2 = SASDGetValue(gSASc, rcode, "UTIL2")
   out_UTIL3 = SASDGetValue(gSASc, rcode, "UTIL3")
   out_UTIL4 = SASDGetValue(gSASc, rcode, "UTIL4")
   out_PERCENT_R1 = SASDGetValue(gSASc, rcode, "PERCENT_R1")
   out_PERCENT_R2 = SASDGetValue(gSASc, rcode, "PERCENT_R2")
   out_PERCENT_R3 = SASDGetValue(gSASc, rcode, "PERCENT_R3")
   out_PERCENT_R4 = SASDGetValue(gSASc, rcode, "PERCENT_R4")
   out_REMARK_REQ = SASDGetValue(gSASc, rcode, "REMARK_REQ")
   
   out_EQ_STATUS_NAME = SASDGetValue(gSASc, rcode, "EQ_STATUS_NAME")
   
   OrgName = out_ORG_NAME
   orgSCode = out_ORG_CODE_SCODE
   budgetYear = out_BUDGET_YEAR
   
   ReDim pData(CONST_COL_COUNT) As String
   start = 0
   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.fontSize = 10 'G_FONTSIZEDETAIL
   mVSP.fontBold = G_FONTBOLDDETAIL
   recordPerPage = 0
   
   If mPara("FORM") = "EMSS501" Then
      HighPrintCommit = GetCommitTextHeight(14, False)
   End If
   
   For i = 1 To val(out_row_count)
   
      pData(CONST_PERIOD) = Trim$(GetParam(out_Period, lng_Period, blnEOF))
      pData(CONST_REPORT_NAME) = Trim$(GetParam(out_report_name, lng_report_name, blnEOF))
      pData(CONST_REPORT_POS) = Trim$(GetParam(out_report_Pos, lng_report_Pos, blnEOF))
      pData(CONST_REPORT_DATE) = Trim$(GetParam(out_report_Date, lng_report_Date, blnEOF))
      pData(CONST_PS_NAME) = Trim$(GetParam(out_ps_name, lng_ps_name, blnEOF))
      pData(CONST_PS_POS) = Trim$(GetParam(out_ps_Pos, lng_ps_Pos, blnEOF))
      pData(CONST_PS_DATE) = Trim$(GetParam(out_ps_Date, lng_ps_Date, blnEOF))
      
      If pData(CONST_REPORT_DATE) <> "" Then
         pData(CONST_REPORT_DATE) = ThaiDate(pData(CONST_REPORT_DATE))
      End If
      If pData(CONST_PS_DATE) <> "" Then
         pData(CONST_PS_DATE) = ThaiDate(pData(CONST_PS_DATE))
      End If
      
      pData(CONST_ROW_COUNT) = out_row_count
      pData(CONST_PLAN_MAJOR_ID) = out_PLAN_MAJOR_ID
      pData(CONST_BUDGET_YEAR) = out_BUDGET_YEAR
      pData(CONST_ORG_ID) = out_ORG_ID
      pData(CONST_ORG_CODE_SCODE) = out_ORG_CODE_SCODE
      pData(CONST_ORG_NAME) = out_ORG_NAME
      pData(CONST_EQ_ORDER) = Trim$(GetParam(out_EQ_ORDER, lng_EQ_ORDER, blnEOF))
      pData(CONST_DOH_NO) = Format_Machine((GetParam(out_doh_no, lng_doh_no, blnEOF)))
      pData(CONST_OWNER_ORG_CODE_SCODE) = Trim$(GetParam(out_owner_org_code_scode, lng_owner_org_code_scode, blnEOF))
      If pData(CONST_OWNER_ORG_CODE_SCODE) <> "" Then
         OrgCode = Left$(pData(CONST_OWNER_ORG_CODE_SCODE), 3)
         OrgSubCode = Right$(pData(CONST_OWNER_ORG_CODE_SCODE), 2)
         pData(CONST_OWNER_ORG_CODE_SCODE) = OrgCode & "-" & OrgSubCode
      End If
      pData(CONST_METER) = Trim$(GetParam(out_METER, lng_METER, blnEOF))
      pData(CONST_OUT_METER_T) = Trim$(GetParam(out_OUT_METER_T, lng_OUT_METER_T, blnEOF))
      pData(CONST_OUT_METER_D) = Trim$(GetParam(out_OUT_METER_D, lng_OUT_METER_D, blnEOF))
      pData(CONST_OUT_REPAIR_DATE) = Trim$(GetParam(out_OUT_REPAIR_DATE, lng_OUT_REPAIR_DATE, blnEOF))
      pData(CONST_OUT_REPAIR_DATE) = ThaiDate(pData(CONST_OUT_REPAIR_DATE))
      pData(CONST_MAJOR_EXPENSE) = Trim$(GetParam(out_MAJOR_EXPENSE, lng_MAJOR_EXPENSE, blnEOF))
      If pData(CONST_MAJOR_EXPENSE) <> "" Then
         pData(CONST_MAJOR_EXPENSE) = Format_Number(pData(CONST_MAJOR_EXPENSE))
      End If
      pData(CONST_EXP1) = Trim$(GetParam(out_EXP1, lng_EXP1, blnEOF))
      If pData(CONST_EXP1) <> "" Then
         pData(CONST_EXP1) = Format_Number(pData(CONST_EXP1))
      End If
      pData(CONST_EXP2) = Trim$(GetParam(out_EXP2, lng_EXP2, blnEOF))
      If pData(CONST_EXP2) <> "" Then
         pData(CONST_EXP2) = Format_Number(pData(CONST_EXP2))
      End If
      pData(CONST_EXP3) = Trim$(GetParam(out_EXP3, lng_EXP3, blnEOF))
      If pData(CONST_EXP3) <> "" Then
         pData(CONST_EXP3) = Format_Number(pData(CONST_EXP3))
      End If
      pData(CONST_EXP4) = Trim$(GetParam(out_EXP4, lng_EXP4, blnEOF))
      If pData(CONST_EXP4) <> "" Then
         pData(CONST_EXP4) = Format_Number(pData(CONST_EXP4))
      End If
      pData(CONST_UTIL1) = Trim$(GetParam(out_UTIL1, lng_UTIL1, blnEOF))
      pData(CONST_UTIL2) = Trim$(GetParam(out_UTIL2, lng_UTIL2, blnEOF))
      pData(CONST_UTIL3) = Trim$(GetParam(out_UTIL3, lng_UTIL3, blnEOF))
      pData(CONST_UTIL4) = Trim$(GetParam(out_UTIL4, lng_UTIL4, blnEOF))
      pData(CONST_PERCENT_R1) = Trim$(GetParam(out_PERCENT_R1, lng_PERCENT_R1, blnEOF))
      If pData(CONST_PERCENT_R1) <> "" Then
         pData(CONST_PERCENT_R1) = Format_Number(pData(CONST_PERCENT_R1))
      End If
      pData(CONST_PERCENT_R2) = Trim$(GetParam(out_PERCENT_R2, lng_PERCENT_R2, blnEOF))
      If pData(CONST_PERCENT_R2) <> "" Then
         pData(CONST_PERCENT_R2) = Format_Number(pData(CONST_PERCENT_R2))
      End If
      pData(CONST_PERCENT_R3) = Trim$(GetParam(out_PERCENT_R3, lng_PERCENT_R3, blnEOF))
      If pData(CONST_PERCENT_R3) <> "" Then
         pData(CONST_PERCENT_R3) = Format_Number(pData(CONST_PERCENT_R3))
      End If
      pData(CONST_PERCENT_R4) = Trim$(GetParam(out_PERCENT_R4, lng_PERCENT_R4, blnEOF))
      If pData(CONST_PERCENT_R4) <> "" Then
         pData(CONST_PERCENT_R4) = Format_Number(pData(CONST_PERCENT_R4))
      End If
      
      pData(CONST_EQ_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))
      
      pData(CONST_REMARK_REQ) = Trim$(GetParam(out_REMARK_REQ, lng_REMARK_REQ, blnEOF))
         
      If start = 0 Then
'         Call PrintHeaderReport(out_ORG_NAME, out_ORG_CODE_SCODE, out_BUDGET_YEAR)
         start = 1
      End If
      
      If pData(CONST_PERIOD) = Period Or i = 1 Then
         Period = pData(CONST_PERIOD)
         psDate = pData(CONST_PS_DATE)
         psName = pData(CONST_PS_NAME)
         psPos = pData(CONST_PS_POS)
         SignName = pData(CONST_REPORT_NAME)
         SignPos = pData(CONST_REPORT_POS)
         signDate = pData(CONST_REPORT_DATE)
         
         Call GetData(pData)
         Call PrintDetailF502
      Else
         FlagBetween = True
         Period = pData(CONST_PERIOD)
         psDate = pData(CONST_PS_DATE)
         psName = pData(CONST_PS_NAME)
         psPos = pData(CONST_PS_POS)
         SignName = pData(CONST_REPORT_NAME)
         SignPos = pData(CONST_REPORT_POS)
         signDate = pData(CONST_REPORT_DATE)
         mVSP.NewPage
         recordPerPage = 0
'         Call PrintHeaderReport(mReport.ORG_NAME, mReport.ORG_CODE_SCODE, mReport.BUDGET_YEAR)
         Call GetData(pData)
         Call PrintDetailF502
      End If
   Next
   mVSP.EndDoc
   Call PrintOverlayPageNo(mVSP, , 0)
Else
   lng_PLAN_MAJOR_ID = 1
   lng_BUDGET_YEAR = 1
   lng_ORG_ID = 1
   lng_ORG_CODE_SCODE = 1
   lng_ORG_NAME = 1
   lng_EQ_ORDER = 1
   lng_doh_no = 1
   lng_owner_org_code_scode = 1
   lng_METER = 1
   lng_OUT_METER_T = 1
   lng_OUT_METER_D = 1
   lng_OUT_REPAIR_DATE = 1
   lng_MAJOR_EXPENSE = 1
   lng_EXP1 = 1
   lng_EXP2 = 1
   lng_EXP3 = 1
   lng_EXP4 = 1
   lng_UTIL1 = 1
   lng_UTIL2 = 1
   lng_UTIL3 = 1
   lng_UTIL4 = 1
   lng_PERCENT_R1 = 1
   lng_PERCENT_R2 = 1
   lng_PERCENT_R3 = 1
   lng_PERCENT_R4 = 1
   lng_REMARK_REQ = 1
   lng_EQ_STATUS_NAME = 1

   Preview_Report = False
   in_BUDGET_YEAR1 = Trim$(str(val(mPara("YEAR_REPORT")) - 3))
   in_BUDGET_YEAR2 = Trim$(str(val(mPara("YEAR_REPORT")) - 2))
   in_BUDGET_YEAR3 = Trim$(str(val(mPara("YEAR_REPORT")) - 1))
   in_BUDGET_YEAR4 = Trim$(str(val(mPara("YEAR_REPORT")) - 0))
   in_ORG_ID = Trim$(mPara("ORG_ID"))
   If Trim$(mPara("FLAG_ALL")) = "N" Then
      in_FLAG_YEARLY = "N"
   ElseIf Trim$(mPara("FLAG_ALL")) = "Y" Then
      in_FLAG_YEARLY = "Y"
   Else
      in_FLAG_YEARLY = "A"
   End If
   in_PERIOD = mPara("PERIOD")
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR1", in_BUDGET_YEAR1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR2", in_BUDGET_YEAR2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR3", in_BUDGET_YEAR3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR4", in_BUDGET_YEAR4) Then GoTo BEFORE_EXIT
   
   
   Select Case mPara("FORM")
      Case "EMSS501"
         If Not SASDAddVar(gSASc, pSASD, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "FLAG_YEARLY", in_FLAG_YEARLY) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "PERIOD", in_PERIOD) Then GoTo BEFORE_EXIT
         mServiceName = "E5_GetPlanDesc"
         
      Case "EMSS503"
         If Not SASDAddVar(gSASc, pSASD, "PLAN_APPR_ID", mPara("PLAN_APPR_ID")) Then GoTo BEFORE_EXIT
         mServiceName = "E5_RepEMSF503"
         
      Case "REPORT"
         If Not SASDAddVar(gSASc, pSASD, "F_ORG_CODE", mPara("F_ORG_CODE")) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "T_ORG_CODE", mPara("T_ORG_CODE")) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "F_EQ_TYPE_CODE", mPara("F_EQ_TYPE_CODE")) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "T_EQ_TYPE_CODE", mPara("T_EQ_TYPE_CODE")) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "STATUS", mPara("STATUS")) Then GoTo BEFORE_EXIT
         mServiceName = "E5_RepEMSR512"
         
      Case Else
         GoTo BEFORE_EXIT
   End Select

   
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   out_row_count = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   out_COL_COUNT = SASDGetValue(gSASc, rcode, "COL_COUNT")
   out_PLAN_MAJOR_ID = SASDGetValue(gSASc, rcode, "PLAN_MAJOR_ID")
   out_BUDGET_YEAR = SASDGetValue(gSASc, rcode, "BUDGET_YEAR")
   out_ORG_ID = SASDGetValue(gSASc, rcode, "ORG_ID")
   out_ORG_CODE_SCODE = SASDGetValue(gSASc, rcode, "ORG_CODE_SCODE")
   out_ORG_NAME = SASDGetValue(gSASc, rcode, "ORG_NAME")
   out_EQ_ORDER = SASDGetValue(gSASc, rcode, "EQ_ORDER")
   out_doh_no = SASDGetValue(gSASc, rcode, "DOH_NO")
   out_owner_org_code_scode = SASDGetValue(gSASc, rcode, "OWNER_ORG_CODE_SCODE")
   out_METER = SASDGetValue(gSASc, rcode, "METER")
   out_OUT_METER_T = SASDGetValue(gSASc, rcode, "OUT_METER_T")
   out_OUT_METER_D = SASDGetValue(gSASc, rcode, "OUT_METER_D")
   out_OUT_REPAIR_DATE = SASDGetValue(gSASc, rcode, "OUT_REPAIR_DATE")
   out_MAJOR_EXPENSE = SASDGetValue(gSASc, rcode, "MAJOR_EXPENSE")
   out_EXP1 = SASDGetValue(gSASc, rcode, "EXP1")
   out_EXP2 = SASDGetValue(gSASc, rcode, "EXP2")
   out_EXP3 = SASDGetValue(gSASc, rcode, "EXP3")
   out_EXP4 = SASDGetValue(gSASc, rcode, "EXP4")
   out_UTIL1 = SASDGetValue(gSASc, rcode, "UTIL1")
   out_UTIL2 = SASDGetValue(gSASc, rcode, "UTIL2")
   out_UTIL3 = SASDGetValue(gSASc, rcode, "UTIL3")
   out_UTIL4 = SASDGetValue(gSASc, rcode, "UTIL4")
   out_PERCENT_R1 = SASDGetValue(gSASc, rcode, "PERCENT_R1")
   out_PERCENT_R2 = SASDGetValue(gSASc, rcode, "PERCENT_R2")
   out_PERCENT_R3 = SASDGetValue(gSASc, rcode, "PERCENT_R3")
   out_PERCENT_R4 = SASDGetValue(gSASc, rcode, "PERCENT_R4")
   
   out_EQ_STATUS_NAME = SASDGetValue(gSASc, rcode, "EQ_STATUS_NAME")
   
   out_REMARK_REQ = SASDGetValue(gSASc, rcode, "REMARK_REQ")
   
   OrgName = out_ORG_NAME
   orgSCode = out_ORG_CODE_SCODE
   budgetYear = out_BUDGET_YEAR
   
   ReDim pData(CONST_COL_COUNT) As String
   start = 0
   
   Call SET_FormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   mVSP.FontName = G_FONTNAMEDETAIL
   mVSP.fontSize = 10 'G_FONTSIZEDETAIL
   mVSP.fontBold = G_FONTBOLDDETAIL
   recordPerPage = 0
   
   If mPara("FORM") = "EMSS501" Then
      HighPrintCommit = GetCommitTextHeight(14, False)
   End If
   
   For i = 1 To val(out_row_count)
      pData(CONST_ROW_COUNT) = out_row_count
      pData(CONST_PLAN_MAJOR_ID) = out_PLAN_MAJOR_ID
      pData(CONST_BUDGET_YEAR) = out_BUDGET_YEAR
      pData(CONST_ORG_ID) = out_ORG_ID
      pData(CONST_ORG_CODE_SCODE) = out_ORG_CODE_SCODE
      pData(CONST_ORG_NAME) = out_ORG_NAME
      pData(CONST_EQ_ORDER) = Trim$(GetParam(out_EQ_ORDER, lng_EQ_ORDER, blnEOF))
      pData(CONST_DOH_NO) = Format_Machine((GetParam(out_doh_no, lng_doh_no, blnEOF)))
      pData(CONST_OWNER_ORG_CODE_SCODE) = Trim$(GetParam(out_owner_org_code_scode, lng_owner_org_code_scode, blnEOF))
      If pData(CONST_OWNER_ORG_CODE_SCODE) <> "" Then
         OrgCode = Left$(pData(CONST_OWNER_ORG_CODE_SCODE), 3)
         OrgSubCode = Right$(pData(CONST_OWNER_ORG_CODE_SCODE), 2)
         pData(CONST_OWNER_ORG_CODE_SCODE) = OrgCode & "-" & OrgSubCode
      End If
      pData(CONST_METER) = Trim$(GetParam(out_METER, lng_METER, blnEOF))
      pData(CONST_OUT_METER_T) = Trim$(GetParam(out_OUT_METER_T, lng_OUT_METER_T, blnEOF))
      pData(CONST_OUT_METER_D) = Trim$(GetParam(out_OUT_METER_D, lng_OUT_METER_D, blnEOF))
      pData(CONST_OUT_REPAIR_DATE) = Trim$(GetParam(out_OUT_REPAIR_DATE, lng_OUT_REPAIR_DATE, blnEOF))
      pData(CONST_OUT_REPAIR_DATE) = ThaiDate(pData(CONST_OUT_REPAIR_DATE))
      pData(CONST_MAJOR_EXPENSE) = Trim$(GetParam(out_MAJOR_EXPENSE, lng_MAJOR_EXPENSE, blnEOF))
      If pData(CONST_MAJOR_EXPENSE) <> "" Then
         pData(CONST_MAJOR_EXPENSE) = Format_Number(pData(CONST_MAJOR_EXPENSE))
      End If
      pData(CONST_EXP1) = Trim$(GetParam(out_EXP1, lng_EXP1, blnEOF))
      If pData(CONST_EXP1) <> "" Then
         pData(CONST_EXP1) = Format_Number(pData(CONST_EXP1))
      End If
      pData(CONST_EXP2) = Trim$(GetParam(out_EXP2, lng_EXP2, blnEOF))
      If pData(CONST_EXP2) <> "" Then
         pData(CONST_EXP2) = Format_Number(pData(CONST_EXP2))
      End If
      pData(CONST_EXP3) = Trim$(GetParam(out_EXP3, lng_EXP3, blnEOF))
      If pData(CONST_EXP3) <> "" Then
         pData(CONST_EXP3) = Format_Number(pData(CONST_EXP3))
      End If
      pData(CONST_EXP4) = Trim$(GetParam(out_EXP4, lng_EXP4, blnEOF))
      If pData(CONST_EXP4) <> "" Then
         pData(CONST_EXP4) = Format_Number(pData(CONST_EXP4))
      End If
      pData(CONST_UTIL1) = Trim$(GetParam(out_UTIL1, lng_UTIL1, blnEOF))
      pData(CONST_UTIL2) = Trim$(GetParam(out_UTIL2, lng_UTIL2, blnEOF))
      pData(CONST_UTIL3) = Trim$(GetParam(out_UTIL3, lng_UTIL3, blnEOF))
      pData(CONST_UTIL4) = Trim$(GetParam(out_UTIL4, lng_UTIL4, blnEOF))
      pData(CONST_PERCENT_R1) = Trim$(GetParam(out_PERCENT_R1, lng_PERCENT_R1, blnEOF))
      If pData(CONST_PERCENT_R1) <> "" Then
         pData(CONST_PERCENT_R1) = Format_Number(pData(CONST_PERCENT_R1))
      End If
      pData(CONST_PERCENT_R2) = Trim$(GetParam(out_PERCENT_R2, lng_PERCENT_R2, blnEOF))
      If pData(CONST_PERCENT_R2) <> "" Then
         pData(CONST_PERCENT_R2) = Format_Number(pData(CONST_PERCENT_R2))
      End If
      pData(CONST_PERCENT_R3) = Trim$(GetParam(out_PERCENT_R3, lng_PERCENT_R3, blnEOF))
      If pData(CONST_PERCENT_R3) <> "" Then
         pData(CONST_PERCENT_R3) = Format_Number(pData(CONST_PERCENT_R3))
      End If
      pData(CONST_PERCENT_R4) = Trim$(GetParam(out_PERCENT_R4, lng_PERCENT_R4, blnEOF))
      If pData(CONST_PERCENT_R4) <> "" Then
         pData(CONST_PERCENT_R4) = Format_Number(pData(CONST_PERCENT_R4))
      End If
      
      pData(CONST_EQ_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))
      
      pData(CONST_REMARK_REQ) = Trim$(GetParam(out_REMARK_REQ, lng_REMARK_REQ, blnEOF))
         
      If start = 0 Then
'         Call PrintHeaderReport(out_ORG_NAME, out_ORG_CODE_SCODE, out_BUDGET_YEAR)
         start = 1
      End If
      
      Call GetData(pData)
      Call PrintDetail
   Next
   mVSP.EndDoc
      Call PrintOverlayPageNo(mVSP, , 0)
End If
   Preview_Report = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Sub GetData(pData() As String)
On Error GoTo ErrHandle

   mReport.Period = pData(CONST_PERIOD)
   mReport.REPORT_NAME = pData(CONST_REPORT_NAME)
   mReport.REPORT_POS = pData(CONST_REPORT_POS)
   mReport.REPORT_DATE = pData(CONST_REPORT_DATE)
   mReport.PS_NAME = pData(CONST_PS_NAME)
   mReport.PS_POS = pData(CONST_PS_POS)
   mReport.PS_Date = pData(CONST_PS_DATE)
   mReport.ROW_COUNT = pData(CONST_ROW_COUNT)
   mReport.BUDGET_YEAR = pData(CONST_BUDGET_YEAR)
   mReport.ORG_ID = pData(CONST_ORG_ID)
   mReport.ORG_CODE_SCODE = pData(CONST_ORG_CODE_SCODE)
   mReport.ORG_NAME = pData(CONST_ORG_NAME)
   mReport.EQ_ORDER = pData(CONST_EQ_ORDER)
   mReport.DOH_NO = pData(CONST_DOH_NO)
   mReport.OWNER_ORG_CODE_SCODE = pData(CONST_OWNER_ORG_CODE_SCODE)
   mReport.METER = pData(CONST_METER)
   mReport.OUT_METER_T = pData(CONST_OUT_METER_T)
   mReport.OUT_METER_D = pData(CONST_OUT_METER_D)
   mReport.OUT_REPAIR_DATE = pData(CONST_OUT_REPAIR_DATE)
   mReport.MAJOR_EXPENSE = pData(CONST_MAJOR_EXPENSE)
   mReport.EXP1 = pData(CONST_EXP1)
   mReport.EXP2 = pData(CONST_EXP2)
   mReport.EXP3 = pData(CONST_EXP3)
   mReport.EXP4 = pData(CONST_EXP4)
   mReport.UTIL1 = pData(CONST_UTIL1)
   mReport.UTIL2 = pData(CONST_UTIL2)
   mReport.UTIL3 = pData(CONST_UTIL3)
   mReport.UTIL4 = pData(CONST_UTIL4)
   mReport.PERCENT_R1 = pData(CONST_PERCENT_R1)
   mReport.PERCENT_R2 = pData(CONST_PERCENT_R2)
   mReport.PERCENT_R3 = pData(CONST_PERCENT_R3)
   mReport.PERCENT_R4 = pData(CONST_PERCENT_R4)
   
   mReport.EQ_STATUS_NAME = pData(CONST_EQ_STATUS_NAME)
   
   mReport.REMARK_REQ = pData(CONST_REMARK_REQ)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sDetail As String, sDetail2 As String
Dim curY As String
Dim metercomplete As String
Dim calNewPage As Double
   
   CountItemPrint = CountItemPrint + 1
   If mReport.OUT_METER_D <> "" And mReport.OUT_METER_T <> "" Then
      metercomplete = FormatMeter(Format_Number(mReport.OUT_METER_T, 0, True), Format_Number(mReport.OUT_METER_D, 0, True))
   Else
      metercomplete = ""
   End If
   sDetail = mReport.EQ_ORDER & "|" & mReport.DOH_NO & "|" & mReport.OWNER_ORG_CODE_SCODE & "|" & Format_Number(mReport.METER, 0, True) & "|" & metercomplete
   sDetail = sDetail & "|" & mReport.OUT_REPAIR_DATE & "|" & mReport.MAJOR_EXPENSE & "|" & mReport.EXP1
   sDetail = sDetail & "|" & mReport.EXP2 & "|" & mReport.EXP3 & "|" & mReport.EXP4 & "|" & mReport.UTIL1
   sDetail = sDetail & "|" & mReport.PERCENT_R1 & "|" & mReport.UTIL2 & "|" & mReport.PERCENT_R2
   sDetail = sDetail & "|" & mReport.UTIL3 & "|" & mReport.PERCENT_R3 & "|" & mReport.UTIL4 & "|" & mReport.PERCENT_R4
   sDetail = sDetail & "|" & mReport.EQ_STATUS_NAME
   
   sDetail2 = "|" & mReport.REMARK_REQ
   With mVSP
'*******************************เก็บค่า*********************
   lngFSize = .fontSize
   blnFBold = .fontBold
   tblBorder = .TableBorder
'***********************************************************
   .fontSize = 10
   .fontBold = False
   .TableBorder = tbAll
   .TextAlign = taLeftMiddle
   Dim detailHeight As Double
   detailHeight = 0
   
   CalTextHeight CONST_FORMAT_DETAIL1, sDetail, detailHeight
   CalTextHeight CONST_FORMAT_DETAIL2, sDetail2, detailHeight
   
   If mPara("FORM") = "EMSS501" Then
      calNewPage = detailHeight + HighPrintCommit
   Else
      calNewPage = detailHeight
   End If
   
   If .currentY + calNewPage > .PageHeightBeforeNewPage Then
      .NewPage
   End If

   Call .AddTable_MAdj(CONST_FORMAT_DETAIL1, sDetail, mCol, "||||||0.95|0.95|0.95|0.95|0.95|||||||||")
   curY = .currentY
   Call .AddTable(CONST_FORMAT_DETAIL2, "", sDetail2, mCol, , , , , , True)
   
   'ใช้ตีเส้นแบบ  tball ไม่ได้เพราะว่ามีปัญหาเส้นไม่ตรงไม่รู้ว่าเพราะอะไรเลยต้องแก้โดยวิธีการนี้
   'Call .DrawLine(.MarginLeft, curY, .MarginLeft, .currentY)
   'Call .DrawLine(.PageWidth - .MarginRight, curY, .PageWidth - .MarginRight, .currentY)
   'Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)

'***************************คืนค่า*****************************
     .fontSize = lngFSize
     .fontBold = blnFBold
     .TableBorder = tblBorder
'**************************************************************

   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetailF502()
On Error GoTo ErrHandle

Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sDetail As String, sDetail2 As String
Dim curY As String
Dim metercomplete As String
Dim calNewPage As Double
 
   CountItemPrint = CountItemPrint + 1
   If mReport.OUT_METER_D <> "" And mReport.OUT_METER_T <> "" Then
      metercomplete = FormatMeter(Format_Number(mReport.OUT_METER_T, 0, True), Format_Number(mReport.OUT_METER_D, 0, True))
   Else
      metercomplete = ""
   End If
   sDetail = mReport.EQ_ORDER & "|" & mReport.DOH_NO & "|" & mReport.OWNER_ORG_CODE_SCODE & "|" & Format_Number(mReport.METER, 0, True) & "|" & metercomplete
   sDetail = sDetail & "|" & mReport.OUT_REPAIR_DATE & "|" & mReport.MAJOR_EXPENSE & "|" & mReport.EXP1
   sDetail = sDetail & "|" & mReport.EXP2 & "|" & mReport.EXP3 & "|" & mReport.EXP4 & "|" & mReport.UTIL1
   sDetail = sDetail & "|" & mReport.PERCENT_R1 & "|" & mReport.UTIL2 & "|" & mReport.PERCENT_R2
   sDetail = sDetail & "|" & mReport.UTIL3 & "|" & mReport.PERCENT_R3 & "|" & mReport.UTIL4 & "|" & mReport.PERCENT_R4
   sDetail = sDetail & "|" & mReport.EQ_STATUS_NAME
   
   sDetail2 = "|" & mReport.REMARK_REQ
   With mVSP
'*******************************เก็บค่า*********************
   lngFSize = .fontSize
   blnFBold = .fontBold
   tblBorder = .TableBorder
'***********************************************************
   .fontSize = 10
   .fontBold = False
   .TableBorder = tbAll
   .TextAlign = taLeftMiddle
   Dim detailHeight As Double
   detailHeight = 0
   
   CalTextHeight CONST_FORMAT_DETAIL1, sDetail, detailHeight
   CalTextHeight CONST_FORMAT_DETAIL2, sDetail2, detailHeight
   
   If mPara("FORM") = "REPORT" Then
      calNewPage = detailHeight
   Else
      calNewPage = detailHeight + HighPrintCommit
   End If
   
   If .currentY + calNewPage > .PageHeightBeforeNewPage Then
      .NewPage
   End If

   Call .AddTable_MAdj(CONST_FORMAT_DETAIL1, sDetail, mCol, "||||||0.95|0.95|0.95|0.95|0.95|||||||||")
   .TableBorder = tbColumns
   curY = .currentY
   Call .AddTable(CONST_FORMAT_DETAIL2, "", sDetail2, mCol, , , , , , True)
   'ใช้ตีเส้นแบบ  tball ไม่ได้เพราะว่ามีปัญหาเส้นไม่ตรงไม่รู้ว่าเพราะอะไรเลยต้องแก้โดยวิธีการนี้
   Call .DrawLine(.MarginLeft, curY, .MarginLeft, .currentY)
   Call .DrawLine(.PageWidth - .MarginRight - 10, curY, .PageWidth - .MarginRight - 10, .currentY)
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
'***************************คืนค่า*****************************
     .fontSize = lngFSize
     .fontBold = blnFBold
     .TableBorder = tblBorder
'**************************************************************

   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Function DecodePlanRepairEqStatus(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case "W"
         DecodePlanRepairEqStatus = "รออนุมัติ"
      Case "A"
         DecodePlanRepairEqStatus = "อนุมัติ"
      Case "D"
         DecodePlanRepairEqStatus = "ไม่อนุมัติ"
      Case "C"
         DecodePlanRepairEqStatus = "ยกเลิกอนุมัติ"
      Case "X"
         DecodePlanRepairEqStatus = "ทั้งหมด"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodePlanRepairEqStatus")
   err.Raise gErrhandler.LastErrNo, "DecodePlanRepairEqStatus", gErrhandler.LastErrMsg
End Function

Private Function GetCommitTextHeight(ByVal fontSize As Integer, ByVal fontBold As Boolean) As Double
On Error GoTo ErrHandle
    Dim tmpFontSize As Integer
    Dim tmpFontBold As Boolean
    
    Dim textHeight As Double
    Dim printData As String
    Dim printFormat As String
    
    printFormat = "<30|<30|<30" & VSP_NEW_LINE
    
    tmpFontSize = mVSP.fontSize
    tmpFontBold = mVSP.fontBold
    mVSP.fontSize = fontSize
    mVSP.fontBold = fontBold
    
    textHeight = 0
    
    printData = "||"
    CalTextHeight printFormat, printData, textHeight
    printData = "|" & "รับรองว่าข้อมูลข้างต้นเป็นข้อมูลที่ถูกต้องตามความจริง" & "|"
    CalTextHeight printFormat, printData, textHeight
    printData = "||"
    CalTextHeight printFormat, printData, textHeight
    
    printFormat = "12|>6|^18|<8|6|>6|^18|<6|20" & VSP_NEW_LINE
    
    printData = "|ลงชื่อ||ผู้ทำรายงาน||ลงชื่อ||ผู้รับรอง|"
    CalTextHeight printFormat, printData, textHeight
    
    printData = "|(|" & mPara("SIGNNAME") & "|)||(|" & mPara("PSNAME") & "|)|"
    CalTextHeight printFormat, printData, textHeight
    
    printData = "|ตำแหน่ง|" & mPara("SIGNPOS") & "|||ตำแหน่ง|" & mPara("PSPOS") & "||"
    CalTextHeight printFormat, printData, textHeight
    
    printData = "|วันที่|" & mPara("SIGNDATE") & "|||วันที่|" & mPara("PSDATE") & "||"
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
