VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF306"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF306"
Private Const REPORT_NAME As String = ""

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date
Private mCArrReportN As CGrdArray
Private mCArrPetrol As CGrdArray
Private mCol() As Long

Private Const MAX_N = 8
Private Const MAX_PETROL = 20

Private mStartYofHeaderN As Double 'Y position begin of header
Private mStartYofHeaderPetrol As Double 'Y position begin of header
Private mblPrintLeftLineN As Boolean

'/* Varable for service E3_GetServiceCard return */

Private Const CONST_N_COLCOUNT = 8
Private Const CONST_N_DOC_DATE = 0
Private Const CONST_N_SERVICE_CODE = 1
Private Const CONST_N_METER_DEFINE = 2
Private Const CONST_N_ORG_CODE_SCODE_RENT = 3
Private Const CONST_N_ORG_NAME = 4
Private Const CONST_N_METER_ACTUAL_T = 5
Private Const CONST_N_METER_ACTUAL_D = 6
Private Const CONST_N_OBSTACLE = 7

Private Const CONST_PETROL_COLCOUNT = 1
Private Const CONST_PETROL_GRADE_CODE = 0



Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   mdteNow = Now
   
   Set mCArrReportN = New CGrdArray
   Set mCArrPetrol = New CGrdArray
   mCArrReportN.init (CONST_N_COLCOUNT)
   mCArrPetrol.init (CONST_PETROL_COLCOUNT)
   
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Set mCArrReportN = Nothing
   Set mCArrPetrol = Nothing
   
   Exit Sub
   
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub


Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Property Set clsReport_CGridArray(RHS As CGrdArray)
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


Private Function GetData(errcode) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String
   
   Dim lngMeterDefine As Long
   Dim strOrg As String

   GetData = False
   
   strServiceName = "E3_GetServiceCard"
         
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mParam("DOH_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "METER_DEFINE", mParam("METER_DEFINE")) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_List(gSASc, lngSout, , , True) Then GoTo BEFORE_EXIT

   ReDim pData(CONST_N_COLCOUNT - 1) As String

   lngRecordCount = val(SASDGetValue(gSASc, lngSout, "RECORD_COUNT"))
   For i = 1 To MAX_N


      lngRow = i - 1
      pData(CONST_N_DOC_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "DOC_DATE", lngRow))
      pData(CONST_N_SERVICE_CODE) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_CODE", lngRow)
      pData(CONST_N_METER_DEFINE) = SASDGetValue_Array(gSASc, lngSout, "METER_DEFINE", lngRow)
      pData(CONST_N_ORG_CODE_SCODE_RENT) = Format_OrgAddress(SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_RENT", lngRow))
      pData(CONST_N_OBSTACLE) = SASDGetValue_Array(gSASc, lngSout, "OBSTACLE", lngRow)
      pData(CONST_N_METER_ACTUAL_T) = SASDGetValue_Array(gSASc, lngSout, "METER_ACTUAL_T", lngRow)
      pData(CONST_N_METER_ACTUAL_D) = SASDGetValue_Array(gSASc, lngSout, "METER_ACTUAL_D", lngRow)
      
      If Not mCArrReportN.Add(pData) Then GoTo BEFORE_EXIT
   Next i
   

   


   strServiceName = "E3_LstPetrolGrade"
         
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_List(gSASc, lngSout, , , True) Then GoTo BEFORE_EXIT

   ReDim pData(CONST_PETROL_COLCOUNT - 1) As String

   lngRecordCount = val(SASDGetValue(gSASc, lngSout, "RECORD_COUNT"))
   For i = 1 To lngRecordCount

      lngRow = i - 1
      pData(CONST_PETROL_GRADE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_CODE", lngRow)
      
      If Not mCArrPetrol.Add(pData) Then GoTo BEFORE_EXIT

   Next i


   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Private Function Operate(blnPreview As Boolean, errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim i As Long

   Operate = False
   
   If Not GetData(errcode) Then GoTo BEFORE_EXIT
   
With mVSP
   .PaperSize = pprA4
   .Orientation = orPortrait
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP
   .StartDoc (True)

   .FontName = "CordiaUPC" 'G_FONTNAMEDETAIL
   .FontSize = G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
   strFormat = "^!10|^!15|^!15|^!25|^!15" & VSP_NEW_LINE
   
   
   
   For i = 1 To mCArrReportN.ItemCount
      strprint = mCArrReportN(i, CONST_N_SERVICE_CODE) & "|" & _
               mCArrReportN(i, CONST_N_METER_DEFINE) & "|" & _
               FormatMeter(mCArrReportN(i, CONST_N_METER_ACTUAL_T), mCArrReportN(i, CONST_N_METER_ACTUAL_D)) & "|" & _
               "|" & _
               mCArrReportN(i, CONST_N_DOC_DATE) & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   Next i
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of signature
   
   strFormat = "<75|<!25" & VSP_NEW_LINE
   strprint = "พนักงานขับ หรือ|ฉบับที่" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strFormat = "<55|<20|<!25" & VSP_NEW_LINE
   strprint = "พนักงานควบคุม|บัตรบริการ|ออกที่" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of signature
   
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeaderN, .currentY) 'left line of N


'   Call .DrawLine(.MarginLeft, .PageHeight / 2, .PageWidth - .MarginRight, .PageHeight / 2) 'line half page
   
   .currentY = (.PageHeight / 2) + .MarginTop + 500
   
   

   '/* print Petrol
   mStartYofHeaderPetrol = .currentY
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of petrol
   
   strFormat = "7|^6|!7  |<!4|<!4|<!4|<!4|<!4|<!4|!4|<!4|<!4|<!4|<!4|<!4|<!4|<!4|<!4|<!4|<!4|<!4|<!4|<!4" & VSP_NEW_LINE
   
   For i = 0 To MAX_PETROL 'mCArrPetrol.ItemCount
      If i = 0 Then
         strprint = "|น้ำมันหล่อลื่น||"
      ElseIf i = MAX_PETROL Then
         strprint = strprint & mCArrPetrol(i, CONST_PETROL_GRADE_CODE) & VSP_NEW_LINE
      Else
         strprint = strprint & mCArrPetrol(i, CONST_PETROL_GRADE_CODE) & "|"
      End If
   Next i
   .StartTable
      Call .AddTable(strFormat, "", strprint, mCol, , , , , False)
      Call .TableCell(1, tcVertical, 1, 2)
      For i = 4 To MAX_PETROL + 3
         Call .TableCell(1, tcVertical, 1, i)
      Next i
   .EndTable
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'line between petrol header
   
   For i = 1 To mCArrReportN.ItemCount
      strprint = "|" & mCArrReportN(i, CONST_N_SERVICE_CODE) & "|||||||||||||||||||||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   Next i
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of petrol
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeaderPetrol, .currentY) 'left line of petrol
   
   .EndDoc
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


Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String

   If Not mblnPrintHeader Then GoTo BEFORE_EXIT
With mVSP

   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of header

   strFormat = "^!10|^!15|^!15|^!40" & VSP_NEW_LINE
   strprint = "รหัสบริการ|กำหนดการบริการ|มิเตอร์ที่ทำการบริการ|การบริการ" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 4, 4)
   
   
   strFormat = "^!10|^!15|^!15|^!25|^!15" & VSP_NEW_LINE
   strprint = "|||พนักงานหล่อลื่น|วันที่" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of header
   
End With
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim LastY As Double

   If Not mblnNewPage Then GoTo BEFORE_EXIT

With mVSP
   .FontName = "CordiaUPC" 'G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   
   
   
   .currentY = .MarginTop + 500
   
   
   mStartYofHeaderN = .currentY
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of report
   
   
   LastY = .currentY
   strFormat = "<10|<20|<!35|<!15" & VSP_NEW_LINE
   strprint = "|หมายเลขเครื่องจักรกล|" & mParam("DOH_NO") & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .currentY = LastY
   .FontName = "CordiaUPC" 'G_FONTNAMEPAGEDATE
   .FontSize = G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   strprint = "|||กรมทางหลวง" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   LastY = .currentY
   .FontName = "CordiaUPC" 'G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   strFormat = "<10|^!55|<!15" & VSP_NEW_LINE
   strprint = "|กรุณาเข้ารับบริการตามมิเตอร์ที่กำหนด|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .currentY = LastY
   .FontName = "CordiaUPC" 'G_FONTNAMEPAGEDATE
   .FontSize = G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   strprint = "||เริ่มใช้ 1 ก.พ. 26" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   
   PrintHeader
   
End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub



