VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF206"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSF206"
Private Const SCREEN_ID = "EMSF206"
Private Const TITLE_NAME = "ขอแก้ไขค่าเช่า"
Private Const TITLE_NAME2 = "เงินทุนหมุนเวียนค่าเช่าเครื่องจักรกลของกรมทางหลวง"
Private Const C_ORIENTATION = orPortrait


Private Const CONST_ADJ_Y = 100
Private Const CD_DOC_DATE = 0
Private Const CD_SEND_DATE = 1
Private Const CD_RENTER_DATE = 2
Private Const CD_LESSOR_DATE = 3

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

Private sumAmt As Double
Dim flaglastrec As Boolean
Dim flagBeginPrictCause As Boolean
Dim strPrint As String
Dim pcol() As Long
Dim mYY As Double
Dim mFlag_Chk_Use As Boolean
Private mLock As clsLockUI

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
Public Property Let ReporterName(Name As String)
   mReporterName = Name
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

Public Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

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
Dim strFormat As String
Dim tmpFont As String
Dim Wingdings2 As String
Dim CHK As String
Dim nonChk As String
Dim strPrint2 As String
Dim y1 As Double
Wingdings2 = "Wingdings 2"
CHK = "R"
nonChk = "ฃ"

   strFormat = "<50|50;"
   Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 1, 2)
   Call DrawLineVerticalSpecial(mvsp, pcol, strFormat, 1, mYY, mvsp.currentY)
   Call DrawLineVerticalSpecial(mvsp, pcol, strFormat, 3, mYY, mvsp.currentY)
   
   
   If Not flaglastrec Then GoTo BEFORE_EXIT
   
   With mvsp
      .Text = vbNewLine
      .Text = vbNewLine
      tmpFont = .FontName
      '.FontName = Wingdings2
      
      strFormat = "<70|>5|<25;"
      If frmEMSS279.chkAdjY.value = "1" Or frmEMSS279.chkAdjY.value = "-1" Then
         strPrint = "|" & CHK & "|อนุมัติ;"
         strPrint2 = "|" & nonChk & "|ไม่อนุมัติ;"
      ElseIf frmEMSS279.chkAdjN.value = "1" Or frmEMSS279.chkAdjN.value = "-1" Then
         strPrint = "|" & nonChk & "|อนุมัติ;"
         strPrint2 = "|" & CHK & "|ไม่อนุมัติ;"
      Else
         strPrint = "|" & nonChk & "|อนุมัติ;"
         strPrint2 = "|" & nonChk & "|ไม่อนุมัติ;"
      End If
      .StartTable
         Call .AddTable(strFormat, "", strPrint, pcol())
         Call .AddTable(strFormat, "", strPrint2, pcol())
         Call .TableCell(Wingdings2, tcFontName, 1, 2)
         Call .TableCell(Wingdings2, tcFontName, 2, 2)
      .EndTable
      '.FontName = tmpFont
      .Text = vbNewLine
      .Text = vbNewLine
      
      strFormat = ">16|^25|<10|^5|>10|^25|<10;"
      strPrint = "(ลงชื่อ)||ผู้เช่า||(ลงชื่อ)||ผู่ให้เช่า"
      Call .AddTable(strFormat, "", strPrint, pcol())
      .penStyle = psDot
      y1 = mvsp.currentY
      mvsp.currentY = mvsp.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 2, 2)
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 6, 6)
      mvsp.currentY = y1
      mvsp.penStyle = psSolid
      
      strPrint = "(| " & frmEMSS279.txtRenterName.Text & " |)||(|" & frmEMSS279.cboLessorName.Text & "|)"
      Call .AddTable(strFormat, "", strPrint, pcol())
      .penStyle = psDot
      y1 = mvsp.currentY
      mvsp.currentY = mvsp.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 2, 2)
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 6, 6)
      mvsp.currentY = y1
      mvsp.penStyle = psSolid
  
      strPrint = "ตำแหน่ง|" & frmEMSS279.txtRenterPos.Text & "|||ตำแหน่ง|" & frmEMSS279.txtLessorPos.Text & "|"
      Call .AddTable(strFormat, "", strPrint, pcol())
      .penStyle = psDot
      y1 = mvsp.currentY
      mvsp.currentY = mvsp.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 2, 2)
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 6, 6)
      mvsp.currentY = y1
      mvsp.penStyle = psSolid
      strFormat = ">15|^4|^6|^6|^5|^6|<3|^10|>9|^4|^6|^6|^5|^6|<9;"
      
      strPrint = ConvertDate(frmEMSS279.mskDate(CD_RENTER_DATE).Text) & "|||" & ConvertDate(frmEMSS279.mskDate(CD_LESSOR_DATE).Text) & "|;"
      Call .AddTable(strFormat, "", strPrint, pcol())
      .penStyle = psDot
      y1 = mvsp.currentY
      mvsp.currentY = mvsp.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 2, 2)
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 4, 4)
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 6, 6)
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 10, 10)
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 12, 12)
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 14, 14)
      mvsp.currentY = y1
      mvsp.penStyle = psSolid
   End With

   
BEFORE_EXIT:
   Call PrintFooterGlobal(mvsp, "EMSS295")
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub
Private Function ConvertDate(sDate As String) As String
On Error GoTo ErrHandle
   Dim data() As String
   
   data = Split(sDate, "/")
   If sDate <> gConstMskDate Then
      ConvertDate = "วันที่|" & val(data(0)) & "|เดือน|" & ShortMonthTH(val(data(1))) & "|พ.ศ.|" & data(2)
   Else
      ConvertDate = "วันที่||เดือน||พ.ศ.|"
   End If
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConvertDate")
   Err.Raise gErrhandler.LastErrNo, "ConvertDate", gErrhandler.LastErrMsg
End Function
Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim strFormat As String
mYY = mvsp.currentY
   If flagBeginPrictCause Then
      strFormat = "<50|50;"
      Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 1, 2)
   End If
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub




Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strFormat As String
Dim txtHei As Double
Dim defineHei As Double
   Operate = False
      With mvsp

      flaglastrec = False
      flagBeginPrictCause = False
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 1000 'G_MARGINLEFT
      .MarginRight = 1000 'G_MARGINRIGHT
      .Orientation = C_ORIENTATION
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL + 2
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbNone
      .Text = vbNewLine
      .Text = vbNewLine
      .FontBold = True
      strFormat = "<10|<90;"
      strPrint = "เรื่อง|" & TITLE_NAME & ";"
      .FontSize = 16
      
      Call .AddTable(strFormat, "", strPrint, pcol, , , , , , True)
      
      .FontSize = G_FONTSIZEDETAIL + 2
      If gSelectBudget = "F" Then
         strPrint = "|งาน" & TITLE_NAME2
      Else
         strPrint = "|นอก" & TITLE_NAME2
      End If
      strPrint = strPrint & ";"
      Call .AddTable(strFormat, "", strPrint, pcol, , , , , , True)
      
      .FontBold = False
      
      .Text = vbNewLine
      .Text = vbNewLine
      strFormat = "<12|<38|<9|41;"
      strPrint = "เลขที่เอกสาร|" & frmEMSS279.txtAdjDocNo.Text & _
                 "|ลงวันที่|" & frmEMSS279.mskDate(CD_DOC_DATE).Text & ";"
      .StartTable
         Call .AddTable(strFormat, "", strPrint, pcol, , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(True, tcFontBold, 1, 3)
      .EndTable

      strFormat = "<19|<31|<6|<5|<17|<22;"
      strPrint = "อ้างอิงสัญญเช่าเลขที่|" & frmEMSS279.txtRentDocNo.Text & _
                 "|งวดที|" & frmEMSS279.txtInstalNo.Text & "|วันที่ส่งฝ่ายบัญชี|" & _
                 frmEMSS279.mskDate(CD_SEND_DATE).Text & ";"
                 
      .StartTable
         Call .AddTable(strFormat, "", strPrint, pcol, , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(True, tcFontBold, 1, 3)
         Call .TableCell(True, tcFontBold, 1, 5)
      .EndTable
      
      
      strFormat = "<6|<44|<16|34;"
      strPrint = "ผู้เช่า|" & frmEMSS279.txtRenterCode.Text & "  " & frmEMSS279.txtRenterDesc.Text & _
                 "|ศูนย์เครื่องจักรกล|" & frmEMSS279.txtRenterOrgCode.Text & "  " & frmEMSS279.txtRenterOrgName.Text & ";"
      .StartTable
         Call .AddTable(strFormat, "", strPrint, pcol, , , , , , True)
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(True, tcFontBold, 1, 3)
      .EndTable
      
      .Text = vbNewLine
      .Text = vbNewLine
      
      .FontBold = True
      strFormat = "<50|50;"
      strPrint = "สาเหตุที่ขอแก้ไขค่าเช่า|;"
      Call .AddTable(strFormat, "", strPrint, pcol, , , , , , True)
      mYY = .currentY
      .FontBold = False
      Call DrawLineHorizonSpecial(mvsp, pcol, strFormat, 1, 2)
      txtHei = 0
      
      strFormat = "<100|;"
      strPrint = vbNewLine & vbNewLine & vbNewLine & vbNewLine & vbNewLine & vbNewLine
      Call CalculateTable(strFormat, strPrint, defineHei)
      
      strPrint = frmEMSS279.txtAdjCause.Text
      For i = 0 To 5
         strPrint = strPrint & vbNewLine
         Call CalculateTable(strFormat, strPrint & "|;", txtHei)
         If txtHei > defineHei Then Exit For
      Next i
      strPrint = strPrint & "|;"
      flagBeginPrictCause = True
      Call .AddTable(strFormat, "", strPrint, pcol, , , , , , True)
      flagBeginPrictCause = False
      
      
      
      flaglastrec = True
    '  mYY = .currentY
   '  Call Print_FootPage
      .EndDoc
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
'      .TableBorder = tbAll
'      strprint = "รวมทั้งหมด " & mArray.ItemCount & " รายการ|" & Format_Number(sumAmt) & "|;"
'      Call .AddTable(strformat, "", strprint, pCol)
'
'      .TableBorder = tbNone
   
'      strformat = ">45|>5|^20|<10;"
'
'
'      strprint = "|||;"
'      Call .AddTable(strformat, "", strprint, pCol)
'
'      strprint = "|ลงชื่อ||ผู้รายงาน;"
'      Call .AddTable(strformat, "", strprint, pCol)
'
'      .penStyle = psDot
'      y1 = mVSP.currentY
'      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
'      Call DrawLineHorizonSpecial(mVSP, pCol(), strformat, 3, 3)
'      mVSP.currentY = y1
'      mVSP.penStyle = psSolid
'
'
'      strprint = "|(| " & mReporterName & "|);"
'      Call .AddTable(strformat, "", strprint, pCol)
'
'
'      .penStyle = psDot
'      y1 = mVSP.currentY
'      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
'      Call DrawLineHorizonSpecial(mVSP, pCol(), strformat, 3, 3)
'      mVSP.currentY = y1
'      mVSP.penStyle = psSolid
'
'
'
'      strprint = "|ตำแหน่ง| " & mReporerPos & "|;"
'      Call .AddTable(strformat, "", strprint, pCol)
'
'      .penStyle = psDot
'      y1 = mVSP.currentY
'      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
'      Call DrawLineHorizonSpecial(mVSP, pCol(), strformat, 3, 3)
'      mVSP.currentY = y1
'      mVSP.penStyle = psSolid
'
'
'      strprint = "|ลงวันที่| " & mReporterDate & "|;"
'      Call .AddTable(strformat, "", strprint, pCol)
'
'      .penStyle = psDot
'      y1 = mVSP.currentY
'      mVSP.currentY = mVSP.currentY - CONST_ADJ_Y
'      Call DrawLineHorizonSpecial(mVSP, pCol(), strformat, 3, 3)
'      mVSP.currentY = y1
'      mVSP.penStyle = psSolid
      
   
   End With
'=======================================================================

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_FootPage")
   Err.Raise gErrhandler.LastErrNo, "Print_FootPage", gErrhandler.LastErrMsg
End Sub
Private Sub CalculateTable(ByVal strFormat As String, ByVal strPrint As String, ByRef TextHeight As Double)
On Error GoTo ErrHandle
   
   With mvsp
      .CalcTable = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, pcol) & strPrint

      TextHeight = TextHeight + .TextHei
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTable")
   Err.Raise gErrhandler.LastErrNo, "CalculateTable", gErrhandler.LastErrMsg
End Sub

