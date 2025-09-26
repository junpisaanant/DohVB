VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS294"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSF294"
Private Const SCREEN_ID = "EMSF294"
Private Const TITLE_NAME = "การตรวจสอบเครื่องจักรกลที่ไม่มีสัญญาเช่าประจำวัน"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<30|^40|>30;"
Private Const C_HEAD_FILE_FORMAT2 As String = "<70|>30;"
Private Const C_HEAD_FILE_FORMAT3 As String = "<8|<22|^40|>30;"   'for rectangle
Private Const COLUMN_FORMAT  As String = "^5|^10|^11|^8|^14|^24|^10|^6|^6|^6;"
Private Const COLUMN_FORMAT2  As String = "^5|^10|^11|^8|^7|^7|^24|^10|^6|^6|^6;"
Private Const DETAIL_FORMAT  As String = "^5|^10|<11|^8|^7|^7|<24|>10|>6|>6|^6;"

Private Const CONST_ADJ_Y = 100
Private Const CONST_COL_COUNT = 15
Private Const CONST_COL_SEQ = 0
Private Const CONST_COL_DOH_NO = 1
Private Const CONST_COL_EQ_STATUS_NAME = 2
Private Const CONST_COL_EQ_STATUS_DATETIME = 3
Private Const CONST_COL_FLAG_READY_USE_Y = 4
Private Const CONST_COL_FLAG_READY_USE_N = 5
Private Const CONST_COL_CAUSE = 6
Private Const CONST_COL_METER = 7
Private Const CONST_COL_WORK_R = 8
Private Const CONST_COL_WORK_S = 9
Private Const CONST_COL_UPD_DATETIME = 10
Private Const CONST_COL_DOH_ID = 11
Private Const CONST_COL_FLAG_READY_USE = 12
Private Const CONST_COL_FLAG_RENT_CON = 13
Private Const CONST_COL_EQ_STATUS = 14


Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Private mReporterName As String
Private mReporerPos As String
Private mReporterDate As String
Private mDocDate As String
Private mFlagHoliday As String
Private sumAmt As Double
Dim flaglastrec As Boolean
Dim strprint As String
Dim pCol() As Long
Dim mYY As Double
Dim mFlag_Chk_Use As Boolean
Private countFlagY As Long
Private countFlagN As Long
Private countRentCon As Long
Private mOverleyY As Double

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
Public Property Let FLAG_HOLIDAY(val As String)
   mFlagHoliday = val
End Property
Public Property Let DOC_DATE(val As String)
   mDocDate = val
End Property
Public Property Let ReporterName(name As String)
   mReporterName = name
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

   Call PrintFooterGlobal(mvsp, "EMSF294")
   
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
   Dim sholiday As String
   With mvsp
      
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      .TableBorder = tbNone
      .filename = G_FONTNAMETOP

      .FontSize = 9
      mOverleyY = .currentY
      
      sholiday = IIf(mFlagHoliday = "Y", " (วันหยุด)", "")
      
      Call PrintHeaderGlobal(mvsp, TITLE_NAME & "ที่ " & mDocDate & sholiday, "ศูนย์เครื่องจักรกล " & Format_Org(gUser.ORG_FULLCODE) & " " & gUser.ORG_NAME, strDate)
      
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
Dim mYY2 As Double
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = G_FONTBOLDHEADER
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   mYY = mvsp.currentY
   Call DrawLineHorizonSpecial(mvsp, pCol, COLUMN_FORMAT, 1, 10)
   sTableHead = "ลำดับที่|หมายเลข|สถานะ|สถานะล่าสุด|สถานะพร้อมใช้งาน|สาเหตุที่ไม่พร้อมใช้งาน|มิเตอร์|ซ่อม|รอเช่าใช้|เช่า/ใช้แล้ว;"
   
   Call mvsp.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())
   
   Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT, 5, 5)
   
   
   mYY2 = mvsp.currentY
   
   sTableHead = "|เครื่องจักรกล||ตั้งแต่วันที่|พร้อมใช้|ไม่พร้อมใช้|||(ชั่วโมง)|(ชั่วโมง)|;"
   Call mvsp.AddTable(COLUMN_FORMAT2, "", sTableHead, pCol())
   
   Call DrawLineVerticalSpecial(mvsp, pCol, COLUMN_FORMAT, 1, mvsp.currentY, mYY)
   Call mvsp.DrawLine(mvsp.PageWidth - mvsp.MarginRight, mvsp.currentY, mvsp.PageWidth - mvsp.MarginRight, mYY)
   Call DrawLineHorizonSpecial(mvsp, pCol, COLUMN_FORMAT, 1, 10)
   
   mvsp.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub



Private Function Operate(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim Wingdings2 As String
Dim CHK As String
Dim txtHi As Double
CHK = "P"
Wingdings2 = "Wingdings 2"

   Operate = False
      With mvsp

      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 500 'G_MARGINLEFT
      .MarginRight = 500 'G_MARGINRIGHT
      .Orientation = C_ORIENTATION
'/////////////////////////////////StartDoc//////////////////////////////////////
      .filename = G_FONTNAMETOP
      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      flaglastrec = False
      countFlagY = 0
      countFlagN = 0
      countRentCon = 0

         For i = 1 To mArray.ItemCount
            txtHi = 0
            strprint = i & "|" & mArray(i, CONST_COL_DOH_NO) & "|" & _
                       mArray(i, CONST_COL_EQ_STATUS_NAME) & "|" & _
                       mArray(i, CONST_COL_EQ_STATUS_DATETIME) & "|||" & _
                       mArray(i, CONST_COL_CAUSE) & "|" & _
                       Format_Number(mArray(i, CONST_COL_METER), 0) & "|" & _
                       mArray(i, CONST_COL_WORK_R) & "|" & _
                       mArray(i, CONST_COL_WORK_S) & "|;"
            
            Call CheckNewPage(mvsp, DETAIL_FORMAT, strprint)
            .StartTable
               Call .AddTable(DETAIL_FORMAT, "", strprint, pCol, , , , , , True)

               If mArray(i, CONST_COL_FLAG_READY_USE) = "Y" Then

                 Call .TableCell(CHK, tcText, 1, 5)
                 Call .TableCell(Wingdings2, tcFontName, 1, 5)
               Else
                 Call .TableCell(CHK, tcText, 1, 6)
                 Call .TableCell(Wingdings2, tcFontName, 1, 6)
               End If

               If mArray(i, CONST_COL_FLAG_RENT_CON) = "Y" Then
                 Call .TableCell(CHK, tcText, 1, 11)
                 Call .TableCell(Wingdings2, tcFontName, 1, 11)
               End If


            .EndTable
            
            If mArray(i, CONST_COL_FLAG_READY_USE) = "Y" Then
               countFlagY = countFlagY + 1
            Else
               countFlagN = countFlagN + 1
            End If
            
            If mArray(i, CONST_COL_FLAG_RENT_CON) = "Y" Then
               countRentCon = countRentCon + 1
            End If
         Next i
         
         flaglastrec = True
         mYY = .currentY
         Call Print_FootPage
         .EndDoc
         Call modUtil.PrintOverlayPageNo(mvsp, , mOverleyY)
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
   strFormat = ">43|>20|<37;"
   With mvsp
   
      .TableBorder = tbNone
      .Text = vbNewLine
      strFormat = ">5|<10|>10|<10|>10|<10|>45;"
      strprint = "พร้อมใช้ :|" & countFlagY & " คัน/เครื่อง|ไม่พร้อมใช้ :|" & countFlagN & " คัน/เครื่อง|เช่า/ใช้แล้ว :|" & countRentCon & " คัน/เครื่อง| ;"
      Call .AddTable(strFormat, "", strprint, pCol)
      
      
      strFormat = ">55|>5|^15|<5;"
      
      
      strprint = "|||;"
      Call .AddTable(strFormat, "", strprint, pCol)
      
      strprint = "|ลงชื่อ||ผู้รายงาน;"
      Call .AddTable(strFormat, "", strprint, pCol)
   
      .penStyle = psDot
      y1 = mvsp.currentY
      mvsp.currentY = mvsp.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pCol(), strFormat, 3, 3)
      mvsp.currentY = y1
      mvsp.penStyle = psSolid
      
   
      strprint = "|(| " & mReporterName & "|);"
      Call .AddTable(strFormat, "", strprint, pCol)
   
   
      .penStyle = psDot
      y1 = mvsp.currentY
      mvsp.currentY = mvsp.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pCol(), strFormat, 3, 3)
      mvsp.currentY = y1
      mvsp.penStyle = psSolid
      
   
   
      strprint = "|ตำแหน่ง| " & mReporerPos & "|;"
      Call .AddTable(strFormat, "", strprint, pCol)
   
      .penStyle = psDot
      y1 = mvsp.currentY
      mvsp.currentY = mvsp.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pCol(), strFormat, 3, 3)
      mvsp.currentY = y1
      mvsp.penStyle = psSolid
      
   
      strprint = "|ลงวันที่| " & mReporterDate & "|;"
      Call .AddTable(strFormat, "", strprint, pCol)
   
      .penStyle = psDot
      y1 = mvsp.currentY
      mvsp.currentY = mvsp.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pCol(), strFormat, 3, 3)
      mvsp.currentY = y1
      mvsp.penStyle = psSolid
      
   
   End With
'=======================================================================

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_FootPage")
   Err.Raise gErrhandler.LastErrNo, "Print_FootPage", gErrhandler.LastErrMsg
End Sub

