VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF392"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF392"
Private Const REPORT_NAME As String = "รายงานประวัติการซ่อม"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mStrNow As String
Private mCArrReport As CGrdArray

Private mStrPrint As String
Private mStrFormat As String
Private mCol() As Long

Private mLineDiff As Double
Private mPrintArea As Double
Private mStartYofHeader As Double 'Y position begin of header
Private mStartYofHeader2 As Double
Private mLastYofPage As Double 'Y position after print record each page
Private mblPrintLeftLine As Boolean

Private Const CONST_COL_COUNT = 13

Private Const CONST_CLOSE_DATE = 0
Private Const CONST_FLAG_FOR_JOB = 1
Private Const CONST_DOC_NO = 2
Private Const CONST_METER_DEFINE = 3
Private Const CONST_METER_ACTUAL = 4
Private Const CONST_SUM_PETROL = 5
Private Const CONST_SUM_PART = 6
Private Const CONST_SUM_LABOUR = 7
Private Const CONST_SUM_PRIVATE = 8
Private Const CONST_SERVICE_CODE = 9
Private Const CONST_OPERATE_NAME = 10

Private Const CONST_DOC_ID = 11
Private Const CONST_FLAG_FOR_JOB_FLAG = 12


Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   
   mblnNewPage = True
   mStrNow = Left$(GetServerUserDate(True), 16)
   
   mLineDiff = 324
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Set mCArrReport = Nothing
   Exit Sub
   
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub


Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Property Set clsReport_CGridArray(RHS As CGrdArray)
   Set mCArrReport = RHS
   Call mCArrReport.init(CONST_COL_COUNT)
End Property

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle
    Call mParam.Add(Item, Key)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
End Function

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg

End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg

End Function

Private Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Previews = Operate(True, errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(False, errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg

End Function

Private Function Operate(blnPreview As Boolean, errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strFormat As String
Dim strprint As String
Dim startYRemark As Double


   Operate = False
   
   Dim pData(CONST_COL_COUNT - 1) As String
   
With mVSP

   .Orientation = orLandscape
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP
   mPrintArea = .PageWidth - .MarginLeft - .MarginRight

   .StartDoc
   .FontName = G_FONTNAMEDETAIL
   .FontSize = G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL

      strFormat = "^!2|<!2|>!2|>!2|>!2|>!2|>!2|>!2|^!2|<!3" & VSP_NEW_LINE '10 col

   mblPrintLeftLine = True

   For i = 1 To mCArrReport.ItemCount

      strprint = mCArrReport(i, CONST_CLOSE_DATE) & "|" & _
                 mCArrReport(i, CONST_DOC_NO) & "|" & _
                 mCArrReport(i, CONST_METER_DEFINE) & "|" & _
                 mCArrReport(i, CONST_METER_ACTUAL) & "|" & _
                 mCArrReport(i, CONST_SUM_PETROL) & "|" & _
                 mCArrReport(i, CONST_SUM_PART) & "|" & _
                 mCArrReport(i, CONST_SUM_LABOUR) & "|" & _
                 mCArrReport(i, CONST_SUM_PRIVATE) & "|" & _
                 mCArrReport(i, CONST_SERVICE_CODE) & "|" & _
                 mCArrReport(i, CONST_OPERATE_NAME) & "|" & _
                 VSP_NEW_LINE

      Call .AddTable(strFormat, "", strprint, mCol)

      mLastYofPage = .currentY

   Next i

   .EndDoc
   
   Call PrintOverlayPageNo(mVSP)
   
End With
   
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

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
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub


Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim strFormat As String

'/* Print Left Line of Auto new page
With mVSP
   If mblPrintLeftLine Then
      strFormat = "^100" & VSP_NEW_LINE
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeader, mLastYofPage) 'left line  of header ,data
   End If
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginLeft, .currentY)
End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim LastY As Double
Dim strFlagForJob As String

   If Not mblnNewPage Then GoTo BEFORE_EXIT
   
With mVSP
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   
   LastY = .currentY
   
strFlagForJob = mParam("FLAG_FOR_JOB_DESC")
If Len(strFlagForJob) > 0 Then
   strFlagForJob = " (" & strFlagForJob & ")"
End If
   
   strFormat = "<30|^40|>30" & VSP_NEW_LINE
   strprint = "|" & REPORT_NAME & strFlagForJob & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
'   .FontName = G_FONTNAMEPAGEDATE
'   .FontSize = G_FONTSIZEPAGEDATE
'   .FontBold = G_FONTBOLDPAGEDATE
'   .currentY = lastY
'   strPrint = "||" & "หน้าที่" & space$(1) & .CurrentPage
'   Call .AddTable(strFormat, "", strPrint, mCol)
   LastY = .currentY
      
   .FontName = G_FONTNAMEPAGEDATE
   .FontSize = G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   .currentY = LastY
   strprint = "||" & "วันที่พิมพ์ :" & space$(1) & mStrNow
   Call .AddTable(strFormat, "", strprint, mCol)
   LastY = .currentY
   
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   
   If Len(mParam("DOH_NO")) > 0 Then
      strprint = "หมายเลขเครื่องจักรกล " & mParam("DOH_NO")
      strprint = "|" & strprint & "|"
      .currentY = LastY
      Call .AddTable(strFormat, "", strprint, mCol)
   End If
   LastY = .currentY
   
   If Trim$(mParam("ORG")) <> gConstOrgAddressFormat Then
      strprint = "สังกัด " & mParam("ORG")
      strprint = "|" & strprint & "|"
      .currentY = LastY
      Call .AddTable(strFormat, "", strprint, mCol)
   End If
   LastY = .currentY
   
   If Len(mParam("MAKE_MODEL_NAME")) > 0 Then
      strprint = "ยี่ห้อ-รุ่น " & mParam("MAKE_MODEL_NAME")
      strprint = "|" & strprint & "|"
      .currentY = LastY
      Call .AddTable(strFormat, "", strprint, mCol)
   End If
   LastY = .currentY
   
'   If Len(mParam("FLAG_FOR_JOB_DESC")) > 0 Then
'      strPrint = "หล่อลื่น/ซ่อม " & mParam("FLAG_FOR_JOB_DESC")
'      strPrint = "|" & strPrint & "|"
'      .currentY = lastY
'      Call .AddTable(strFormat, "", strPrint, mCol)
'   End If
'   lastY = .currentY
   
   If mParam("DATE_FORM") <> gConstMskDate Then
      strprint = "วันที่ " & mParam("DATE_FORM")
      If mParam("DATE_TO") <> gConstMskDate Then
         strprint = strprint & " ถึง " & mParam("DATE_TO")
      End If
      strprint = "|" & strprint & "|"
      .currentY = LastY
      Call .AddTable(strFormat, "", strprint, mCol)
   End If
   LastY = .currentY
   
   .currentY = .currentY + 500
           
   Call PrintHeader
   
End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle

   If Not mblnPrintHeader Then GoTo BEFORE_EXIT

   With mVSP
      
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      
      mStartYofHeader = .currentY
   
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of header
      
      mStrFormat = "^!2|^!2|^!2|^!2|^!2|^!2|^!2|^!2|^!2|^!3" & VSP_NEW_LINE
      mStrPrint = "วันที่ปิดบริการ|เลขที่ พ.6-08/6-01|กำหนดบริการ|มิเตอร์เข้าบริการ|ค่าน้ำมัน|ค่าอะไหล่|ค่าแรงงาน|ค่าจ้าง|รหัสบริการ|หน่วยงานที่ให้บริการ" & VSP_NEW_LINE
      Call .AddTable(mStrFormat, "", mStrPrint, mCol)
     
      mStartYofHeader2 = .currentY

      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginLeft, .currentY) 'top line  of data
       
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


