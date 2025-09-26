VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR310"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSR310"
Private Const SCREEN_ID As String = "EMSR310"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long
'Private const_highfont As Long

Private Const CONST_FORMAT_TABLE = "^35|^10|^38|^17" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "<35|^10|<38|>17" & VSP_NEW_LINE
'*************************************** *
Private Sum As Long                     '*
Private SumAll As Long                  '*
Private init As Long                    '*
Private OldServiceType As String        '*
Private OldServiceCar As String         '*
'*************************************** *
Private Type EMSR310
   ROW_COUNT As String
   SERVICE_TYPE As String
   ORG_CODE_OPERATE As String
   SERVICE_CAR As String
   DOH_NO As String
   EQ_TYPE_CODE As String
   EQ_TYPE_NAME As String
   Cnt As String
End Type

Private mBudgetEquipTypeDesc As String
Private mReport As EMSR310

Private Const CONST_COL_COUNT = 8
Private Const CONST_ROW_COUNT = 0               'จำนวน Record   Number (5)
Private Const CONST_SERVICE_TYPE = 1            '[N]   ประเภทใบสั่งบริการA: หน่วยบริการ B: รถบริการC: รถในประกัน D: จ้างบริการ Char(1)
Private Const CONST_ORG_CODE_OPERATE = 2        '[N]  หน่วยงานให้บริการ VarChar2(5)
Private Const CONST_SERVICE_CAR = 3             '[N] หมายเลขรถบริการ   VarChar2(14)
Private Const CONST_DOH_NO = 4                  '[N]  หมายเลขเครื่องจักร   VarChar2(14)
Private Const CONST_EQ_TYPE_CODE = 5            '[N]   รหัสประเภทเครื่องจักร   Char(2)
Private Const CONST_EQ_TYPE_NAME = 6            '[N]   ประเภทเครื่องจักร VarChar2(50)
Private Const CONST_CNT = 7                     '[N]   จำนวนเครื่องจักร  Number(9)

Private mblLastPage As Boolean

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mPara = New Collection
   
   mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)
   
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
      mPara.Remove (i)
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
   
   
   If mblLastPage = True Then
      mVSP.CancelPrintFile = False
   Else
      mVSP.CancelPrintFile = True
   End If
   
   Call PrintFooter
   
   mVSP.CancelPrintFile = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If

   Call PrintHeaderReport
   Call PrintCondition
   Call PrintHeaderTable
'   Call PrintFooter

   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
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

Private Function Preview_Report(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData() As String
Dim ServiceName As String
Dim blnEOF As Boolean
Dim i As Long

Dim in_BUDGET_EQUIP_TYPE As String              'ประเภทเงินF ในเงินทุน B นอกเงินทุน  Char(1)
Dim in_ORG_ID   As String                       'Id หน่วยงาน Number(9)
Dim in_START_CLOSE_DATE  As String              'วันที่ปิดงาน จาก  Date
Dim in_END_CLOSE_DATE As String                 'วันที่ปิดงานถึง   Date

Dim in_FROM_ORG_ID As String
Dim in_TO_ORG_ID As String
Dim in_FLAG_ALL As String
Dim out_row_count  As String                          'จำนวน Record   Number (5)
Dim out_SERVICE_TYPE As String                   '[N]   ประเภทใบสั่งบริการA: หน่วยบริการ B: รถบริการC: รถในประกัน D: จ้างบริการ Char(1)
Dim out_ORG_CODE_OPERATE As String               '[N]  หน่วยงานให้บริการ VarChar2(5)
Dim out_SERVICE_CAR As String                    '[N] หมายเลขรถบริการ   VarChar2(14)
Dim out_doh_no As String                         '[N]  หมายเลขเครื่องจักร   VarChar2(14)
Dim out_EQ_TYPE_CODE As String                   '[N]   รหัสประเภทเครื่องจักร   Char(2)
Dim out_EQ_TYPE_NAME As String                   '[N]   ประเภทเครื่องจักร VarChar2(50)
Dim out_CNT As String                            '[N]   จำนวนเครื่องจักร  Number(9)

Dim lng_SERVICE_TYPE As Long
Dim lng_ORG_CODE_OPERATE As Long
Dim lng_SERVICE_CAR As Long
Dim lng_doh_no As Long
Dim lng_EQ_TYPE_CODE As Long
Dim lng_EQ_TYPE_NAME As Long
Dim lng_CNT As Long

   lng_SERVICE_TYPE = 1
   lng_ORG_CODE_OPERATE = 1
   lng_SERVICE_CAR = 1
   lng_doh_no = 1
   lng_EQ_TYPE_CODE = 1
   lng_EQ_TYPE_NAME = 1
   lng_CNT = 1

   Preview_Report = False
   in_BUDGET_EQUIP_TYPE = Trim$(mPara("BUDGET_EQUIP_TYPE"))
   in_FROM_ORG_ID = mPara("FROM_ORG_ID")
   in_TO_ORG_ID = mPara("TO_ORG_ID")
   in_FLAG_ALL = mPara("FLAG_ALL")
   in_START_CLOSE_DATE = DateDMY2YMD(Trim$(mPara("START_CLOSE_DATE")))
   in_END_CLOSE_DATE = DateDMY2YMD(Trim$(mPara("END_CLOSE_DATE")))

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_ID", in_FROM_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TO_ORG_ID", in_TO_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_ALL", in_FLAG_ALL) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "START_CLOSE_DATE", in_START_CLOSE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "END_CLOSE_DATE", in_END_CLOSE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT

   ServiceName = "E3_RepEMSR310"
   If Not CallService(gSASc, ServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   out_row_count = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   out_SERVICE_TYPE = SASDGetValue(gSASc, rcode, "SERVICE_TYPE")
   out_ORG_CODE_OPERATE = SASDGetValue(gSASc, rcode, "ORG_CODE_OPERATE")
   out_SERVICE_CAR = SASDGetValue(gSASc, rcode, "SERVICE_CAR")
   out_doh_no = SASDGetValue(gSASc, rcode, "DOH_NO")
   out_EQ_TYPE_CODE = SASDGetValue(gSASc, rcode, "EQ_TYPE_CODE")
   out_EQ_TYPE_NAME = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
   out_CNT = SASDGetValue(gSASc, rcode, "CNT")

   Call SetFormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   ReDim pData(CONST_COL_COUNT - 1)

   For i = 1 To val(out_row_count)
   
      pData(CONST_ROW_COUNT) = out_row_count
      pData(CONST_SERVICE_TYPE) = Trim$(GetParam(out_SERVICE_TYPE, lng_SERVICE_TYPE, blnEOF))
      pData(CONST_ORG_CODE_OPERATE) = Trim$(GetParam(out_ORG_CODE_OPERATE, lng_ORG_CODE_OPERATE, blnEOF))
      pData(CONST_SERVICE_CAR) = Trim$(GetParam(out_SERVICE_CAR, lng_SERVICE_CAR, blnEOF))
      pData(CONST_DOH_NO) = Trim$(GetParam(out_doh_no, lng_doh_no, blnEOF))
      pData(CONST_EQ_TYPE_CODE) = Trim$(GetParam(out_EQ_TYPE_CODE, lng_EQ_TYPE_CODE, blnEOF))
      pData(CONST_EQ_TYPE_NAME) = Trim$(GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF))
      pData(CONST_CNT) = Trim$(GetParam(out_CNT, lng_CNT, blnEOF))

      Call GetData(pData)
      Call PrintDetail(i)

   Next

   mblLastPage = True

   mVSP.EndDoc
   
   Call PrintOverlayPageNo(mVSP)
   
   Preview_Report = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Preview_Report")
   err.Raise gErrhandler.LastErrNo, "Preview_Report", gErrhandler.LastErrMsg
End Function

Private Sub SetFormatPage()
On Error GoTo ErrHandle

   With mVSP
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .PaperSize = pprA4
      .Orientation = orPortrait
      .TableBorder = tbNone
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormatPage")
   err.Raise gErrhandler.LastErrNo, "SetFormatPage", gErrhandler.LastErrMsg
End Sub
Private Sub PrintHeaderReport()
On Error GoTo ErrHandle

Dim sCaption1 As String
Dim sCaption2 As String
Dim sCaption3 As String
Dim sCaption4 As String
Dim CurX As Long
Dim curY As Long

   curY = 720
   CurX = 752
   sCaption1 = "รายงานแสดงจำนวนเครื่องจักรกล/ยานพาหนะที่เข้ารับบริการหล่อลื่น"
'   sCaption2 = "หน้าที่" & mVSP.CurrentPage
   sCaption3 = "วันที่แล้วเสร็จ " & mPara("START_CLOSE_DATE") & " ถึง " & mPara("END_CLOSE_DATE")
   sCaption4 = "วันที่พิมพ์: " & Left$(mPara("DATETIME"), 16)
   With mVSP
      
      .FontName = G_FONTNAMEHEADER
      .TableBorder = tbNone
      .currentX = CurX
      .currentY = curY
'บรรทัดที่1
      .TextAlign = taLeftTop
      .FontBold = False
      .FontSize = 14
      .Text = ""

      .FontBold = True
      .FontSize = 16
      .TextAlign = taCenterTop
      .Text = sCaption1
      
      .TextAlign = taRightTop
      .FontSize = 16
      .FontBold = False
      .Text = "" & vbCrLf
'บรรทัดที่2
      .TextAlign = taLeftTop
      .FontBold = False
      .FontSize = 14
      .Text = mBudgetEquipTypeDesc

      .TextAlign = taCenterTop
      .FontBold = True
      .FontSize = 16
      .Text = sCaption3
      .TextAlign = taRightTop
      .FontBold = False
      .FontSize = 14
      .Text = sCaption4 & vbCrLf
   
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub
Private Sub PrintCondition()
On Error GoTo ErrHandle

Dim sCaption As String
Dim const_format_condition As String
'   const_format_condition = "<80|>20;"
'   sCaption = "ศูนย์เครื่องจักรกล จาก " & mPara("ORG_CODE_SCODE") & " : " & mPara("ORG_NAME") & " ถึง " & mPara("ORG_CODE_SCODE_TO") & " : " & mPara("ORG_NAME_TO")
   
   const_format_condition = ">1772|<8218" & VSP_NEW_LINE
   mVSP.FontSize = 14
   mVSP.FontBold = False

   sCaption = "ศูนย์เครื่องจักรกล จาก|" & mPara("ORG_CODE_SCODE") & " : " & mPara("ORG_NAME")
   Call mVSP.AddTable(const_format_condition, "", sCaption & "|", mCol, , , , , False, True)
   
   sCaption = " ถึง|" & mPara("ORG_CODE_SCODE_TO") & " : " & mPara("ORG_NAME_TO")
   Call mVSP.AddTable(const_format_condition, "", sCaption & "|", mCol, , , , , , True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCondition")
   err.Raise gErrhandler.LastErrNo, "PrintCondition", gErrhandler.LastErrMsg
End Sub
Private Sub PrintHeaderTable()
On Error GoTo ErrHandle

Dim sCaption As String

   mVSP.TableBorder = tbAll
   mVSP.FontSize = 14
   
   sCaption = "หน่วยงานบริการ|รหัสเครื่อง" & vbCrLf & "จักรกล|ประเภทเครื่องจักรกล|จำนวนเครื่องจักรกล"
   Call mVSP.AddTable(CONST_FORMAT_TABLE, "", sCaption, mCol, , , , , , True)
   
      
   mVSP.TableBorder = tbNone

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub
Private Sub GetData(pData() As String)
On Error GoTo ErrHandle

   mReport.ROW_COUNT = pData(CONST_ROW_COUNT)
   mReport.SERVICE_TYPE = pData(CONST_SERVICE_TYPE)
   mReport.ORG_CODE_OPERATE = pData(CONST_ORG_CODE_OPERATE)
   mReport.SERVICE_CAR = pData(CONST_SERVICE_CAR)
   mReport.DOH_NO = pData(CONST_DOH_NO)
   mReport.EQ_TYPE_CODE = pData(CONST_EQ_TYPE_CODE)
   mReport.EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
   mReport.Cnt = pData(CONST_CNT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub
Private Sub PrintDetail(ByVal index As Long)
On Error GoTo ErrHandle

Dim service As String
Dim TbBorder As String
Dim sSum As String
Dim sDetail As String
Dim fBold As String
'Dim CurY As Long
   Select Case Trim$(mReport.SERVICE_TYPE)
      Case SEVICE_TYPE_CENTER_FLAG
         service = SEVICE_TYPE_CENTER_DESC
      Case SEVICE_TYPE_CAR_FLAG
         service = SEVICE_TYPE_CAR_DESC & " : " & Format_Machine(mReport.SERVICE_CAR)
      Case SEVICE_TYPE_WARRANTY_FLAG
         service = SEVICE_TYPE_WARRANTY_DESC
      Case SEVICE_TYPE_PRIVATE_FLAG
         service = SEVICE_TYPE_PRIVAT_DESC
   End Select
   With mVSP
      .FontBold = False
      .FontSize = 14
      .TableBorder = tbNone
      If init = 0 Then
         sDetail = service & "|" & mReport.EQ_TYPE_CODE & "|" & mReport.EQ_TYPE_NAME & "|" & mReport.Cnt
'         CurY = .currentY
         Call .AddTable(CONST_FORMAT_DETAIL, "", sDetail, mCol, , , , , , True)
'         const_highfont = .currentY - CurY
         Sum = Sum + val(Format(mReport.Cnt, "###0"))
         init = 1
      Else
         If mReport.SERVICE_TYPE <> OldServiceType Then
            '**********************************
            TbBorder = .TableBorder    'เก็บค่า
            fBold = .FontBold
            '**********************************
            .TableBorder = tbBottom
            .FontBold = True
            sSum = "||รวม|" & str(Sum)
'            If .currentY + const_highfont > .PageHeight - .MarginBottom Then
'               .NewPage
'            End If
            Call .AddTable(CONST_FORMAT_DETAIL, "", sSum, mCol, , , , , , True)
            SumAll = SumAll + Sum
            Sum = 0
            '**********************************
            .TableBorder = TbBorder    'คืนค่า
            .FontBold = fBold
            '**********************************
            sDetail = service & "|" & mReport.EQ_TYPE_CODE & "|" & mReport.EQ_TYPE_NAME & "|" & mReport.Cnt
            Call .AddTable(CONST_FORMAT_DETAIL, "", sDetail, mCol, , , , , , True)
            Sum = Sum + val(Format(mReport.Cnt, "###0"))
         Else
            If mReport.SERVICE_TYPE = SEVICE_TYPE_CAR_FLAG Then
               If mReport.SERVICE_CAR = OldServiceCar Then
                  sDetail = "|" & mReport.EQ_TYPE_CODE & "|" & mReport.EQ_TYPE_NAME & "|" & mReport.Cnt
                  Sum = Sum + val(Format(mReport.Cnt, "###0"))
'                  If .currentY + const_highfont > .PageHeight - .MarginBottom Then
'                     .NewPage
'                  End If
                  Call .AddTable(CONST_FORMAT_DETAIL, "", sDetail, mCol, , , , , , True)
               Else
                  '**********************************
                  TbBorder = .TableBorder    'เก็บค่า
                  fBold = .FontBold
                  '**********************************
                  .FontBold = True
                  .TableBorder = tbBottom
                  sSum = "||รวม|" & str(Sum)
'                  If .currentY + const_highfont > .PageHeight - .MarginBottom Then
'                     .NewPage
'                  End If
                  Call .AddTable(CONST_FORMAT_DETAIL, "", sSum, mCol, , , , , , True)
                  SumAll = SumAll + Sum
                  Sum = 0
                  '**********************************
                  .TableBorder = TbBorder    'คืนค่า
                  .FontBold = fBold
                  '**********************************
                  sDetail = service & "|" & mReport.EQ_TYPE_CODE & "|" & mReport.EQ_TYPE_NAME & "|" & mReport.Cnt
'                  If .currentY + const_highfont > .PageHeight - .MarginBottom Then
'                     .NewPage
'                  End If
                  Call .AddTable(CONST_FORMAT_DETAIL, "", sDetail, mCol, , , , , , True)
                  Sum = Sum + val(Format(mReport.Cnt, "###0"))
               End If
            Else
               sDetail = "|" & mReport.EQ_TYPE_CODE & "|" & mReport.EQ_TYPE_NAME & "|" & mReport.Cnt
               Sum = Sum + val(Format(mReport.Cnt, "###0"))
'               If .currentY + const_highfont > .PageHeight - .MarginBottom Then
'                  .NewPage
'               End If
               Call .AddTable(CONST_FORMAT_DETAIL, "", sDetail, mCol, , , , , , True)
            End If
         End If
      End If
      If index = val(Format(mReport.ROW_COUNT, "###0")) Then
         '**********************************
         TbBorder = .TableBorder    'เก็บค่า
         fBold = .FontBold
         '**********************************
         .TableBorder = tbBottom
         .FontBold = True
         sSum = "||รวม|" & str(Sum)
'         If .currentY + const_highfont > .PageHeight - .MarginBottom Then
'            .NewPage
'         End If
         Call .AddTable(CONST_FORMAT_DETAIL, "", sSum, mCol, , , , , , True)
         SumAll = SumAll + Sum
         '**********************************
         .TableBorder = TbBorder    'คืนค่า
         .FontBold = fBold
         '**********************************
         
         '**********************************
         TbBorder = .TableBorder    'เก็บค่า
         fBold = .FontBold
         '**********************************
         .TableBorder = tbBottom
         .FontBold = True
         sSum = "||รวมทั้งหมด|" & str(SumAll)
'         If .currentY + const_highfont > .PageHeight - .MarginBottom Then
'            .NewPage
'         End If
         Call .AddTable(CONST_FORMAT_DETAIL, "", sSum, mCol, , , , , , True)
         '**********************************
         .TableBorder = TbBorder    'คืนค่า
         .FontBold = fBold
         '**********************************
      End If
   End With
   OldServiceType = mReport.SERVICE_TYPE
   OldServiceCar = mReport.SERVICE_CAR

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooter()
On Error GoTo ErrHandle

Dim sCaption1 As String
Dim sCaption2 As String
Dim sCaption3 As String
Dim CurX As Long
Dim curY As Long
Dim StartX As Long
Dim startY As Long

   sCaption1 = "รหัสรายงาน: " & SCREEN_ID
   sCaption2 = "กรมทางหลวง"
   sCaption3 = "ผู้พิมพ์: " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   With mVSP
'*************************************************
      curY = .currentY  'เก็บค่า y
      CurX = .currentX  'เก็บค่า x
'*************************************************
      startY = .PageHeight - .MarginBottom
      StartX = .MarginLeft
      .currentY = startY
      .currentX = StartX
      .FontSize = 12
      .FontBold = False
      Call .DrawLine(StartX, startY, .PageWidth - .MarginRight, startY)
      .TextAlign = taLeftBottom
      .Text = sCaption1
      .TextAlign = taCenterBottom
      .Text = sCaption2
      .TextAlign = taRightBottom
      .Text = sCaption3
'*************************************************
      .currentY = curY  'คืนค่า y
      .currentX = CurX  'คืนค่า x
'*************************************************
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintFooter")
   err.Raise gErrhandler.LastErrNo, "PrintFooter", gErrhandler.LastErrMsg
End Sub



