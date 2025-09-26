VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS204"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSS204"
Private Const SCREEN_ID = "EMSS204"
Private Const TITLE_NAME = "บันทึกการปฏิบัติงานของเครื่องจักร"
Private Const C_ORIENTATION = orLandscape


Private Enum COL
   DOC_DATE = 0
   FLAG_HOLIDAY
   ROAD_NO
   ROAD_KM
   WORK_W
   WORK_M
   WORK_C
   WORK_V
   WORK_O
   WORK_F
   WORK_R
   WORK_S
   WORK_N
   WORK_U
   WORK_Y
   METER_END_OF_DAY
   OWN_ORG_NAME
   RENT_CON_ORG_NAME
   FLAG_RENT_CON
   RENT_DOC_NO
   INSTAL_NO
   USE_DOC_NO
   FLAG_REPORT_DESC
   FLAG_READY_USE_DESC
   cause
   EDIT_FLAG
   
   FLAG_REPORT
   FLAG_READY_USE
   TRANS_TO_ORG_ID
   Remark
   METER_STATUS
   OIL_TYPE
   OIL_NAME
   OIL_AMOUNT
   OTHER_ORG_CODE
   Create_User
   CREATE_DATETIME
   Update_User
   UPDATE_DATETIME
   ORG_ID
   ORG_CODE
   ORG_NAME
   OWN_ORG_ID
   OWN_ORG_CODE
   RENT_CON_ORG_ID
   RENT_CON_ORG_CODE
   FLAG_WORK
   MIN_HOUR
   MAX_HOUR
   DRIVER_NAME
   DRIVER_POS
   NOT_READY_CAUSE
   REPL_DOH_ID
   RENT_ID
   RENT_TYPE
   EQ_SET_TYPE_CODE
   EQ_SET_TYPE_NAME
   RENT_DOC_DATE
   USE_DOC_DATE
   COL_COUNT
End Enum

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT   As String
Private DETAIL_FORMAT   As String



Private mcgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private lngTextHeight As Long
Private flaglastrec As Boolean
Private mOverleyY As Double

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
    
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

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
On Error GoTo ErrHandle
   Set mcgrdArray = RHS
   mcgrdArray.init (COL.COL_COUNT)
   
   Exit Property
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_CGridArray")
    Err.Raise gErrhandler.LastErrNo, "clsReport_CGridArray", gErrhandler.LastErrMsg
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

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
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
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   'Set mcgrdArray = New CgrdArray
   If Not Operate(errcode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function


Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
     
      If mVSP.SaveFile Then
        If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
      
      If flaglastrec = True Then mVSP.CancelPrintFile = False
      
      Call PrintFooterGlobal(mVSP, SCREEN_ID)
      
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strSortItem As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strPrint As String
   With mVSP
   
'      TextAlign = .TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
   
      If Not mblnNewPage Then Exit Sub
      
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
      
      
      ' ======= Default Report Head  ================
      mOverleyY = .currentY
      .TableBorder = tbNone

      Call modUtil.PrintHeaderGlobal(mVSP, TITLE_NAME, "ปี " & mParam("YEAR") & " เดือน " & mParam("MONTH_NAME"), "")
      Call print_condition
      Call PrintHeader
      
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
  
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If .CancelPrintFile Then .CancelPrintFile = False
         End If
      End If

   End With
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim pcol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String

 
   If Not mblnPrintHeader Then Exit Sub

   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   mVSP.FontName = G_SRH_FONTNAMEHEADER
   mVSP.FontSize = G_SRH_FONTSIZEHEADER
   mVSP.FontBold = G_SRH_FONTBOLDHEADER
'   sTableHead = "รหัส" & vbCrLf & "ศูนย์ฯ" & vbCrLf & "ที่บันทึก|หมายเลขเครื่องจักรกล|วันที่บันทึก" & _
'                "|วันหยุดY = วันหยุดN = ไม่ใช่|ชื่อพนักงานขับ/ควบคุม|ตำแหน่งพนักงานขับ/ควบคุม" & _
'                "|สภาพมิเตอร์Y = ใช่ได้N = ใช้ไม่ได้|มิเตอร์เลิกงาน|W|M|C|V|O|F|R|S|N|U|น้ำมันเชื้อเพลิง" & _
'                "1=เบนซิล Benzine oil 2=ดีเซล Desel iol 3 = อื่นๆ other oil|น้ำมันเชื้อเพลิง|จำนวนลิตร|หมายเหตุ;"
'   sTableHead = "รหัสศูนย์ฯ" & vbCrLf & "ที่บันทึก|หมายเลขเครื่องจักรกล|วันที่บันทึก" & _
'                "|วันหยุด|ชื่อพนักงานขับ/ควบคุม|ตำแหน่ง" & vbCrLf & "พนักงานขับ/ควบคุม" & _
'                "|สภาพมิเตอร์|มิเตอร์" & vbCrLf & "เลิกงาน|W|M|C|V|O|F|R|S|N|U|น้ำมัน" & vbCrLf & "เชื้อเพลิง" & _
'                "|ชื่อน้ำมันเชื้อเพลิง|จำนวนลิตร|หมายเหตุ;"
   sTableHead = "รหัสศูนย์ฯ" & vbCrLf & "ที่บันทึก|หมายเลขเครื่องจักรกล|วันที่บันทึก" & _
                "|วันหยุด|ชื่อพนักงานขับ/ควบคุม|ตำแหน่ง" & vbCrLf & "พนักงานขับ/ควบคุม" & _
                "|สภาพมิเตอร์|มิเตอร์" & vbCrLf & "เลิกงาน|W|M|C|V|O|F|R|S|N|U|Y|น้ำมัน" & vbCrLf & "เชื้อเพลิง" & _
                "|ชื่อน้ำมันเชื้อเพลิง|จำนวนลิตร;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pcol())
   
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetOilName(sData As String) As String

   Select Case sData
      Case "1": GetOilName = "เบนซิล"
      Case "2": GetOilName = "ดีเซล"
      Case "3": GetOilName = "อื่นๆ"
   End Select

End Function

Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strPrint As String
Dim Row_Num As String
Dim pcol() As Long
Dim StartY As Long
   COLUMN_FORMAT = "^5|^8|^7|^5|^10|^10|^4|^5|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^5|^8|^4|"
   DETAIL_FORMAT = "^5|^8|^7|^5|<10|<10|^4|>5|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|<5|<8|>4|"
   
   Operate = False
   
   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_SRH_MARGINTOP
      .MarginBottom = G_SRH_MARGINBOTTOM
      .MarginLeft = 600 'G_SRH_MARGINLEFT
      .MarginRight = G_SRH_MARGINRIGHT
      flaglastrec = False
      .StartDoc
      
      .FontName = G_SRH_FONTNAMEDETAIL
      .FontSize = G_SRH_FONTSIZEDETAIL
      .FontBold = G_SRH_FONTBOLDDETAIL
      
      
      .TableBorder = tbAll
      
      For i = 1 To mcgrdArray.ItemCount
         strPrint = mcgrdArray(i, COL.ORG_CODE) & "|" & _
                     mParam("DOH_NO") & "|" & _
                     mcgrdArray(i, COL.DOC_DATE) & "|" & _
                     IIf(val(mcgrdArray(i, COL.FLAG_HOLIDAY)) <> 0, "วันหยุด ", "ไม่ใช่" & vbCrLf & "วันหยุด") & "|" & _
                     mcgrdArray(i, COL.DRIVER_NAME) & "|" & _
                     mcgrdArray(i, COL.DRIVER_POS) & "|" & _
                     IIf(mcgrdArray(i, COL.METER_STATUS) = "Y", "ใช้ได้", "ใช้ไม่ได้") & "|" & _
                     mcgrdArray(i, COL.METER_END_OF_DAY) & "|" & _
                     mcgrdArray(i, COL.WORK_W) & "|" & _
                     mcgrdArray(i, COL.WORK_M) & "|" & _
                     mcgrdArray(i, COL.WORK_C) & "|" & _
                     mcgrdArray(i, COL.WORK_V) & "|" & _
                     mcgrdArray(i, COL.WORK_O) & "|" & _
                     mcgrdArray(i, COL.WORK_F) & "|" & _
                     mcgrdArray(i, COL.WORK_R) & "|" & _
                     mcgrdArray(i, COL.WORK_S) & "|" & _
                     mcgrdArray(i, COL.WORK_N) & "|" & _
                     mcgrdArray(i, COL.WORK_U) & "|" & _
                     mcgrdArray(i, COL.WORK_Y) & "|" & _
                     GetOilName(mcgrdArray(i, COL.OIL_TYPE)) & "|" & _
                     mcgrdArray(i, COL.OIL_NAME) & "|" & _
                     FormatNumberEx(mcgrdArray(i, COL.OIL_AMOUNT), 0, True, "-") & "|" & "|"

         Call mVSP.AddTable_MAdj(DETAIL_FORMAT, strPrint, pcol(), "0|0|0|0|0|0.92|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|")
         'Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol())

      Next i
      flaglastrec = True

      .EndDoc
      Call modUtil.PrintOverlayPageNo(mVSP, , mOverleyY)
      .TableBorder = tbNone
   End With


   Operate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function


Private Sub print_condition()
On Error GoTo ErrHandle

Dim strprintcon As String
Dim pcol() As Long
Dim strFormat As String


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub







