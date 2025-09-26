VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS198"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSS198"
Private Const SCREEN_ID = "EMSS198"
Private Const TITLE_NAME = "สืบค้นหมายเลขเครื่องยนต์สำรอง"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<20|^60|>20;"


'1"ลำดับที่"                        10
'2"วันที่บันทึก"                    10
'3"ยี่ห้อเครื่องยนต์"               10
'4"รุ่นเครื่องยนต์"                 15
'5"หมายเลขเครื่องยนต์"              15
'6"เครื่องยนต์เก่า/ใหม่"            10
'7"จากหมายเลขเครื่องจักรกล"         10
'8"การนำไปใช้งาน"                   10
'9"หมายเลขเครื่องจักรกลที่นำไปใช้"  10

   
Private Const COLUMN_FORMAT  As String = "^6|^11|^14|^14|^14|^11|^10|^12|^12;"
Private Const DETAIL_FORMAT  As String = "^6|^11|<14|<14|<14|^11|^10|^12|^12;"

Private Const CONS_DOH_OLD = 0
Private Const CONS_DOH_USE = 1
Private Enum COL
   seq = 0
   DOC_DATE
   EN_MAKE_NAME
   EN_MODEL
   ENGINE_NUM
   NEW_FLAG
   FROM_DOH_NO
   USE_FLAG
   USE_DOH_NO
   EN_RESERVE_ID
   count
End Enum

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private m_strHdrTables(5) As String
Private m_strFormats(5) As String
Private OldOrg_ID As String
Private OldOrg_NAME As String
Dim RowCount As Long
Dim rcode As Long
Dim pData() As String
Dim strprint As String
Dim pDataReturn() As String
Dim mStartYHeader As Double
Dim mLastYofPage As Double
Dim flaglastrec As Boolean
Private mOverleyY As Double

Public Property Set CGridArray(val As CgrdArray)
   Set mArray = val
End Property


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

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Set mArray = Nothing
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
Set mArray = RHS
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

Private Function clsReport_ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(Errcode As Long) As Boolean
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

Private Function clsReport_Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   
   If Not Operate(Errcode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
   Previews = True
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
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
      
      Call PrintFooter
      
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If


BEFORE_EXIT:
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
   Dim strSortItem As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   Dim pCol() As Long
   Dim condition As String
   With mVSP
      
      'TextAlign = mVSP.TextAlign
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
      
      .TableBorder = tbNone

  
      ' ROW 1
      .FontName = G_FONTNAMETOP
      strDate = Left$(GetServerUserDate(True), 16)
     
      .StartTable
      mOverleyY = .currentY
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME & "|;", pCol(), , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "||" & "วันที่พิมพ์:" & strDate & ";", pCol(), , , , , False, True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
      condition = "เงื่อนไข :"
      
      If frmEMSS198.mskDate(0).Text <> gConstMskDate And frmEMSS198.mskDate(1).Text <> gConstMskDate And frmEMSS198.mskDate(0).Text <> frmEMSS198.mskDate(1).Text Then
         condition = condition & " วันที่บันทึก จาก " & frmEMSS198.mskDate(0).Text & " ถึง " & frmEMSS198.mskDate(1).Text & " ,"
      ElseIf frmEMSS198.mskDate(0).Text <> gConstMskDate Then
         condition = condition & " วันที่บันทึก " & frmEMSS198.mskDate(0).Text & " ,"
      End If
            
      If frmEMSS198.txtMakeName.Text <> "" Then
         condition = condition & " ยี่ห้อเครื่องจักรกล [" & frmEMSS198.txtMakeCode.Text & "] " & frmEMSS198.txtMakeName.Text & " ,"
      End If
      
      If frmEMSS198.txtModel.Text <> "" Then
         condition = condition & " รุ่นเครื่องจักรกล " & frmEMSS198.txtModel.Text & " ,"
      End If
      
      If frmEMSS198.txtEngineNum.Text <> "" Then
         condition = condition & " หมายเลขเครื่องยนต์ " & frmEMSS198.txtEngineNum.Text & " ,"
      End If
      
      If frmEMSS198.cboNewFlag.Text <> "" Then
         condition = condition & " เครื่องยนต์เก่า/ใหม่ " & frmEMSS198.cboNewFlag.Text & " ,"
      End If
      
      If frmEMSS198.cboUseFlag.Text <> "" Then
         condition = condition & " การนำไปใช้งาน " & frmEMSS198.cboUseFlag.Text & " ,"
      End If
      
      If frmEMSS198.mskDohNo(CONS_DOH_OLD).Text <> ClearMskEd(frmEMSS198.mskDohNo(CONS_DOH_OLD)) Then
         condition = condition & " จากหมายเลขเครื่องจักรกล " & frmEMSS198.mskDohNo(CONS_DOH_OLD).Text & " ,"
      End If
      
      If frmEMSS198.mskDohNo(CONS_DOH_USE).Text <> ClearMskEd(frmEMSS198.mskDohNo(CONS_DOH_USE)) Then
         condition = condition & " หมายเลขเครื่องจักรกลที่นำไปใช้ " & frmEMSS198.mskDohNo(CONS_DOH_USE).Text & " ,"
      End If
      
         
      If Right$(condition, 1) = "," Then condition = Left$(condition, Len(condition) - 1)
      condition = condition & "|"
      
      Call .AddTable_MAdj("100|;", condition & "|;", pCol(), "0.97")
      
      
      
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
Dim dblLastY As Double
Dim lpos() As Long
Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim m_Y2 As Double
Dim a As Long
   If Not mblnPrintHeader Then Exit Sub
   
   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = 12 'G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   
   dblLastY = mVSP.currentY
   m_Y2 = mVSP.currentY
   Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, 9)
   sTableHead = "ลำดับที่|วันที่บันทึก|ยี่ห้อเครื่องยนต์|รุ่นเครื่องยนต์|หมายเลขเครื่องยนต์|เครื่องยนต์เก่า/ใหม่|จากหมายเลข|การนำไปใช้งาน|หมายเลข;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   sTableHead = "||||||เครื่องจักรกล||เครื่องจักรกลที่นำไปใช้;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   Call DrawLineHorizonSpecial(mVSP, pCol(), COLUMN_FORMAT, 1, 9)
   
   For a = 1 To COL.count
      Call DrawLineVerticalSpecial(mVSP, pCol(), COLUMN_FORMAT, a, m_Y2, mVSP.currentY)
   Next a
   
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String
Dim strfontsize As String

   strfontsize = mVSP.FontSize
   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.FontSize = 12 'G_FONTSIZEBOTTOM
   mVSP.FontBold = G_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.currentX = XX
   mVSP.currentY = yy
   mVSP.FontSize = strfontsize
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub


Private Function Operate(Errcode As Long) As Boolean
On Error GoTo ErrHandle

Dim i As Long
Dim strprint As String
Dim pCol() As Long
Dim Row_id As Long
   Operate = False
      If mArray Is Nothing Then GoTo BEFORE_EXIT
      With mVSP
         .Orientation = C_ORIENTATION
         .MarginTop = G_MARGINTOP
         .MarginBottom = G_MARGINBOTTOM
         .MarginLeft = G_MARGINLEFT
         .MarginRight = G_MARGINRIGHT
         
         m_PWidth = mVSP.PageWidth
         m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
         flaglastrec = False
   
   '/////////////////////////////////StartDoc//////////////////////////////////////
   
         .StartDoc
   
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 12 'G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         For i = 1 To mArray.ItemCount
            Row_id = Row_id + 1
            .TableBorder = tbAll
            strprint = mArray(i, COL.seq) & "|" & _
                       mArray(i, COL.DOC_DATE) & "|" & _
                       mArray(i, COL.EN_MAKE_NAME) & "|" & _
                       mArray(i, COL.EN_MODEL) & "|" & _
                       mArray(i, COL.ENGINE_NUM) & "|" & _
                       mArray(i, COL.NEW_FLAG) & "|" & _
                       mArray(i, COL.FROM_DOH_NO) & "|" & _
                       mArray(i, COL.USE_FLAG) & "|" & _
                       mArray(i, COL.USE_DOH_NO) & "|" & _
                       mArray(i, COL.EN_RESERVE_ID) & "|;"
            Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
             
            mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
         Next i
         
         flaglastrec = True
         .EndDoc
         Call modUtil.PrintOverlayPageNo(mVSP, , mOverleyY)
   '///////////////////////////////  EndDoc  ///////////////////////////////////
      End With
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function





