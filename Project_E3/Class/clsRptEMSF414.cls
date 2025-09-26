VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF414"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "ClsRptEMSF414"
Private Const SCREEN_ID As String = "EMSF414"
Implements clsReport
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mPara As Collection
Private mCol() As Long

Private Const SizeFontHead = 16
Private Const SizeFontHead2 = 14
Private Const SizeFontCondition = 13 '14
Private Const SizeFontTable = 14
Private Const SizeFontDetail = 14
'*************************
Private init As Long    '*
'*************************
Private Const CONST_FORMAT_TABLE = "^20|^50|^30" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_2 = "^30|^70" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL = "^!20|<!50|>30" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_2 = "^!30|<70" & VSP_NEW_LINE

Private Type EMSF414
   MEODEL_WEIGHT_ID As String
   SP_ID As String
   MODEL_NAME As String
   REMARK As String
   CREATE_USER As String
   CREATE_DATETIME As String
   UPDATE_USER As String
   UPDATE_DATETIME As String
   ROW_COUNTn As String
   EQ_SYSTEM_ID As String
   EQ_SYSTEM_CODE As String
   EQ_SYSTEM_NAME As String
   WEIGHT As String
   ROW_COUNTm As String
   EQ_TYPE_CODE As String
   EQ_TYPE_NAME As String
End Type

Private mReport As EMSF414

Private Const CONST_COL_COUNT = 16
Private Const CONST_MODEL_WEIGHT_ID = 0      'ID รูปแบบค่าถ่วงน้ำหนักสภาพ   Number(9)
Private Const CONST_SP_ID = 1                'รหัสชนิดเครื่องจักร  Number(9)
Private Const CONST_MODEL_NAME = 2           'ชื่อรูปแบบค่าถ่วงน้ำหนัก   Varchar2(100)
Private Const CONST_REMARK = 3               'หมายเหตุ Varchar2(250)
Private Const CONST_CREATE_USER = 4          'ผู้สร้าง Varchar2(32)
Private Const CONST_CREATE_DATETIME = 5      'วันที่สร้าง Date
Private Const CONST_UPDATE_USER = 6          'ผู้ปรับปรุง Varchar2(32)
Private Const CONST_UPDATE_DATETIME = 7      'วันที่ปรับปรุง Date
Private Const CONST_ROW_COUNTn = 8           'จำนวน Record n Number(5)
Private Const CONST_EQ_SYSTEM_ID = 9         '[n]   ID ระบบ  Number(9)
Private Const CONST_EQ_SYSTEM_CODE = 10      '[n] รหัสระบบ Varchar2(3)
Private Const CONST_EQ_SYSTEM_NAME = 11      '[n] ชื่อระบบ Varchar2(100)
Private Const CONST_WEIGHT = 12              '[n]   ค่าถ่วงน้ำหนัก Number(5,2)
Private Const CONST_ROW_COUNTm = 13          'จำนวน Record n Number(5)
Private Const CONST_EQ_TYPE_CODE = 14        '[m]   รหัสประเภทเครื่องจักร   Char(2)
Private Const CONST_EQ_TYPE_NAME = 15        'ชื่อประเภทเครื่องจักร   Varchar2 (50)


Private mLastYofHeader As Double 'Y position after print header
Private mTextHeight As Double
Private mblPrintBottomLineBeforeNewPage As Boolean 'flag check print bottom line before new page
Private mYofPrintPageNo As Double



Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mPara = New Collection
   
   mTextHeight = 396 'Font 14
   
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
   With mVSP
   
   If mblPrintBottomLineBeforeNewPage = True Then
      Call .DrawLine(.MarginLeft - 5, .currentY, .PageWidth - .MarginRight, .currentY)
   End If
   
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   Call PrintHeaderReport
   Call PrintCondition(mReport.MODEL_NAME, mReport.SP_ID, mReport.REMARK)
   Call PrintHeaderTable(init)
   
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
Dim i As Long, j As Long

Dim in_model_code  As String              'รหัสรูปแบบค่าถ่วงน้ำหนัก   Varchar2(10)

Dim out_MODEL_WEIGHT_ID   As String       'ID รูปแบบค่าถ่วงน้ำหนักสภาพ   Number(9)
Dim out_SP_ID  As String                  'รหัสชนิดเครื่องจักร  Number(9)
Dim out_model_name  As String             'ชื่อรูปแบบค่าถ่วงน้ำหนัก   Varchar2(100)
Dim out_remark   As String                'หมายเหตุ Varchar2(250)
Dim out_CREATE_USER  As String            'ผู้สร้าง Varchar2(32)
Dim out_CREATE_DATETIME   As String       'วันที่สร้าง Date
Dim out_UPDATE_USER    As String          'ผู้ปรับปรุง Varchar2(32)
Dim out_UPDATE_DATETIME   As String       'วันที่ปรับปรุง Date
Dim out_ROW_COUNTn  As String             'จำนวน Record n Number(5)
Dim out_EQ_SYSTEM_ID As String            '[n]   ID ระบบ  Number(9)
Dim out_EQ_SYSTEM_CODE As String          '[n] รหัสระบบ Varchar2(3)
Dim out_EQ_SYSTEM_NAME As String          '[n] ชื่อระบบ Varchar2(100)
Dim out_WEIGHT As String                  '[n]   ค่าถ่วงน้ำหนัก Number(5,2)
Dim out_ROW_COUNTm  As String             'จำนวน Record n Number(5)
Dim out_EQ_TYPE_CODE As String            '[m]   รหัสประเภทเครื่องจักร   Char(2)
Dim out_EQ_TYPE_NAME   As String          'ชื่อประเภทเครื่องจักร   Varchar2 (50)
Dim page As Integer

   Preview_Report = False
   
   in_model_code = Trim$(mPara("MODEL_CODE"))
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MODEL_CODE", in_model_code) Then GoTo BEFORE_EXIT

   ServiceName = "E4_GetModelWeight"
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

   out_SP_ID = SASDGetValue(gSASc, rcode, "SP_ID")
   out_model_name = SASDGetValue(gSASc, rcode, "MODEL_NAME")
   out_remark = SASDGetValue(gSASc, rcode, "REMARK")
   out_ROW_COUNTn = SASDGetValue(gSASc, rcode, "ROW_COUNTn")
   out_ROW_COUNTm = SASDGetValue(gSASc, rcode, "ROW_COUNTm")
   
   mReport.SP_ID = GetSP_DESC(val(out_SP_ID))
   mReport.MODEL_NAME = Trim$(out_model_name)
   mReport.REMARK = Trim$(out_remark)
   mReport.ROW_COUNTn = Trim$(out_ROW_COUNTn)
   mReport.ROW_COUNTm = Trim$(out_ROW_COUNTm)
   
   Call SetFormatPage
   mVSP.newlineSymbol = VSP_NEW_LINE
   mVSP.TableSep = VSP_TABLE_SEP
   mVSP.StartDoc
   ReDim pData(CONST_COL_COUNT - 1)

   For i = 0 To val(out_ROW_COUNTn) - 1

      out_EQ_SYSTEM_CODE = SASDGetValue(gSASc, rcode, "EQ_SYSTEM_CODE[" & Trim$(str(i)) & "]")
      out_EQ_SYSTEM_NAME = SASDGetValue(gSASc, rcode, "EQ_SYSTEM_NAME[" & Trim$(str(i)) & "]")
      out_WEIGHT = SASDGetValue(gSASc, rcode, "WEIGHT[" & Trim$(str(i)) & "]")

      pData(CONST_EQ_SYSTEM_CODE) = Trim$(out_EQ_SYSTEM_CODE)
      pData(CONST_EQ_SYSTEM_NAME) = Trim$(out_EQ_SYSTEM_NAME)
      pData(CONST_WEIGHT) = Format_Number(Trim$(out_WEIGHT))
            
      mReport.EQ_SYSTEM_CODE = pData(CONST_EQ_SYSTEM_CODE)
      mReport.EQ_SYSTEM_NAME = pData(CONST_EQ_SYSTEM_NAME)
      mReport.WEIGHT = pData(CONST_WEIGHT)
      Call PrintDetail(i, init)
   Next
   For j = 0 To val(out_ROW_COUNTm) - 1
      out_EQ_TYPE_CODE = SASDGetValue(gSASc, rcode, "EQ_TYPE_CODE[" & Trim$(str(j)) & "]")
      out_EQ_TYPE_NAME = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME[" & Trim$(str(j)) & "]")
      
      pData(CONST_EQ_TYPE_CODE) = Trim$(out_EQ_TYPE_CODE)
      pData(CONST_EQ_TYPE_NAME) = Trim$(out_EQ_TYPE_NAME)
      
      mReport.EQ_TYPE_CODE = pData(CONST_EQ_TYPE_CODE)
      mReport.EQ_TYPE_NAME = pData(CONST_EQ_TYPE_NAME)
      Call PrintDetail(j, init)
   Next
   
   mVSP.EndDoc
   
   Call PrintOverlayPageNo(mVSP)
   
'   For page = 1 To mVSP.PageCount
'
'      mVSP.StartOverlay page
'      mVSP.currentY = mYofPrintPageNo
'      mVSP.currentX = 10250
''      mVSP.currentX = (7.3 * 1438)
'      mVSP.FontName = G_FONTNAMEPAGEDATE
'      mVSP.FontSize = 12 'G_FONTSIZEPAGEDATE
'      mVSP.FontBold = G_FONTBOLDPAGEDATE
'      mVSP.Text = "หน้า " & page & " / " & mVSP.PageCount
'
'      mVSP.EndOverlay
'   Next page
   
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
Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sCaption1 As String


   sCaption1 = "|รูปแบบค่าถ่วงน้ำหนักสภาพเครื่องจักรตามระบบ|" & VSP_NEW_LINE
   
   With mVSP
   
   '*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
   '***************************************************
   
      .FontBold = True
      .FontSize = SizeFontHead
      .FontName = G_FONTNAMEHEADER
      .TableBorder = tbNone
      
      mYofPrintPageNo = .currentY
      Call .AddTable("1|^98|1" & VSP_NEW_LINE, "", sCaption1, mCol)
      
   
   '*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
   '***************************************************
   
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub
Private Sub PrintCondition(ByVal modelname As String, ByVal SP_ID As String, ByVal REMARK As String)
On Error GoTo ErrHandle
Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim const_format As String
Dim sCaption As String
Dim sCaption2 As String
   const_format = "<20|<35|<45" & VSP_NEW_LINE
   sCaption = "รหัส : " & mPara("MODEL_CODE") & "|ชื่อ : " & modelname & "|ชนิดเครื่องจักรกล : " & SP_ID
   sCaption2 = "หมายเหตุ : " & REMARK & "||"
   With mVSP
   
   
   '*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
   '***************************************************
   
      .FontSize = SizeFontCondition
      .FontBold = False
      .TableBorder = tbNone
      Call .AddTable(const_format, "", sCaption, mCol)
      Call .AddTable(const_format, "", sCaption2, mCol)
      
   '*******************คืนค่า**************************
      .FontBold = blnFBold
      .FontSize = lngFSize
      .TableBorder = tblBorder
   '***************************************************
      
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCondition")
   err.Raise gErrhandler.LastErrNo, "PrintCondition", gErrhandler.LastErrMsg
End Sub
Private Sub PrintHeaderTable(ByRef init As Long)
On Error GoTo ErrHandle

Dim sCaption1 As String
Dim sCaption2 As String
Dim sCaption3 As String
Dim sCaption4 As String
Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String

Dim Format_Up_Table As String

   Format_Up_Table = "<60|>40" & VSP_NEW_LINE
   With mVSP
   
   '*******************เก็บค่า*************************
   blnFBold = .FontBold
   lngFSize = .FontSize
   tblBorder = .TableBorder
   '***************************************************
   
      If init = 0 Or init = 1 Then
         If init = 0 Then
            sCaption1 = "รายชื่อระบบ" & "|"
            .FontSize = SizeFontTable
            .FontBold = True
            .TableBorder = tbNone
            Call .AddTable(Format_Up_Table, "", sCaption1, mCol)
            init = 1
         End If
            sCaption2 = "รหัสระบบ|ชื่อ|ค่าถ่วงน้ำหนัก"
            .FontSize = SizeFontTable
            .FontBold = False
            .TableBorder = tbAll
            Call .AddTable(CONST_FORMAT_TABLE, "", sCaption2, mCol)
      Else
         If init = 2 Or init = 3 Then
            If init = 2 Then
               sCaption3 = "กำหนดรูปแบบบริการหล่อลื่นกับรุ่นและยี่ห้อ" & "|"
               .FontSize = SizeFontTable
               .FontBold = True
               .TableBorder = tbNone
               Call .AddTable(Format_Up_Table, "", sCaption3, mCol)
               init = 3
            End If
               sCaption4 = "รหัสเครื่องจักรกล|ชื่อเครื่องจักรกล"
               .FontSize = SizeFontTable
               .FontBold = False
               .TableBorder = tbAll
               Call .AddTable(CONST_FORMAT_TABLE_2, "", sCaption4, mCol)
         End If
      End If
      
   '*******************คืนค่า**************************
   .FontBold = blnFBold
   .FontSize = lngFSize
   .TableBorder = tblBorder
   '***************************************************
      
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub
Private Sub PrintDetail(ByVal index As Long, ByRef init As Long)
On Error GoTo ErrHandle
Dim blnFBold As String
Dim lngFSize As String
Dim tblBorder As String
Dim sDetail As String
Dim curY As Long
Dim i As Long
Dim LastPage As Long

   With mVSP
   
   '*******************เก็บค่า*************************
      blnFBold = .FontBold
      lngFSize = .FontSize
      tblBorder = .TableBorder
   '***************************************************
   
   
         .FontBold = False
         .FontSize = SizeFontDetail
         .TableBorder = tbNone
         If init = 1 Then
            sDetail = mReport.EQ_SYSTEM_CODE & "|" & mReport.EQ_SYSTEM_NAME & "|" & mReport.WEIGHT
            curY = .currentY
            LastPage = .CurrentPage
            
            mblPrintBottomLineBeforeNewPage = True
            Call .AddTable(CONST_FORMAT_DETAIL, "", sDetail, mCol)
            mblPrintBottomLineBeforeNewPage = False
            
            If LastPage <> .CurrentPage Then 'New page after add table
               curY = .currentY - mTextHeight
            End If
            Call .DrawLine(.MarginLeft - 5, curY, .MarginLeft - 5, .currentY)
            Call .DrawLine(.PageWidth - .MarginRight, curY, .PageWidth - .MarginRight, .currentY)
            
            If index = val(mReport.ROW_COUNTn) - 1 Then 'line bottom
               Call .DrawLine(.MarginLeft - 5, .currentY, .PageWidth - .MarginRight, .currentY)
               'Call .AddTable(CONST_FORMAT_DETAIL, "", "||", mCol)
               .FreeLine
               init = init + 1
               Call PrintHeaderTable(init)
            End If
         Else
            If init = 3 Then
               sDetail = mReport.EQ_TYPE_CODE & "|" & mReport.EQ_TYPE_NAME
               curY = .currentY
               LastPage = .CurrentPage
               
               mblPrintBottomLineBeforeNewPage = True
               Call .AddTable(CONST_FORMAT_DETAIL_2, "", sDetail, mCol)
               mblPrintBottomLineBeforeNewPage = False
               
               If LastPage <> .CurrentPage Then 'New page after add table
                  curY = .currentY - mTextHeight
               End If
               Call .DrawLine(.MarginLeft - 5, curY, .MarginLeft - 5, .currentY)
               Call .DrawLine(.PageWidth - .MarginRight, curY, .PageWidth - .MarginRight, .currentY)
               
               If index = val(mReport.ROW_COUNTm) - 1 Then 'line bottom
                  Call .DrawLine(.MarginLeft - 5, .currentY, .PageWidth - .MarginRight, .currentY)
               End If
            End If
         End If
         
   '*******************คืนค่า**************************
      .FontBold = blnFBold
      .FontSize = lngFSize
      .TableBorder = tblBorder
   '***************************************************
         
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub
