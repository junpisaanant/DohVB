VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS189"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptEMSS189"
Private Const SCREEN_ID = "EMSS189"
Private Const TITLE_NAME = "สืบค้นความต้องการตามกลุ่มเครื่องจักรกล"

Private Const C_ORIENTATION = orLandscape
Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"
Private Const CONST_COL_COUNT = 9

Private mCgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private lngTextHeight As Long
Private txtEngId_From As String
Private txtEngName_from As String
Private txtEngId_To As String
Private txtEngName_to As String
Private txtRentGroupCode_From As String
Private txtRentGroupName_From As String
Private txtRentGroupCode_To As String
Private txtRentGroupName_To As String
Private mskOrgid_from As String
Private txtOrgName_From As String
Private mskOrgid_To As String
Private txtOrgName_To As String
Private cboType As String
Private BudgetYear As String
Dim flaglastrec As Boolean
Private mOverleyY As Double

Private Sub PrintHeader()
On Error GoTo ErrHandle

   Dim pCol() As Long
   Dim tbdTemp As TableBorderSettings
   Dim sTableHead As String

   Dim Cnt As Long
   Dim i As Long
   Dim j As Long
   Dim inx As Long
   Dim COLUMN_FORMAT As String
   Dim Width As Long
   
   If Not mblnPrintHeader Then Exit Sub

   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   mVSP.FontName = G_SRH_FONTNAMEHEADER
   mVSP.FontSize = G_SRH_FONTSIZEHEADER
   mVSP.FontBold = G_SRH_FONTBOLDHEADER


   '============================== SET FORMAT HEADER ==============================

   For inx = 0 To mCgrdArray.ColumnCount - 1
      If mCgrdArray(mCgrdArray.ItemCount, inx) <> "" Then
      
         If inx <> mCgrdArray.ColumnCount - 1 Then
               sTableHead = sTableHead & mCgrdArray(mCgrdArray.ItemCount, inx) & "|"
         Else
               sTableHead = sTableHead & mCgrdArray(mCgrdArray.ItemCount, inx) & ";"
         End If
         Cnt = Cnt + 1
         
      End If
   Next inx
   
   COLUMN_FORMAT = "^7|^9"

   Width = 100 - (7 + 9 + (Cnt * 6))
   COLUMN_FORMAT = COLUMN_FORMAT & "|^" & Width & "|^9"
   
   For j = 1 To Cnt - 4
      COLUMN_FORMAT = COLUMN_FORMAT & "|^17"
   Next j
   COLUMN_FORMAT = COLUMN_FORMAT & ";"

   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())

   mVSP.TableBorder = tbNone

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function Operate(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim strprint As String
   Dim Row_Num As String
   Dim pCol() As Long
   Dim StartY As Long
   Dim sStatus As String

   Dim j As Long
   Dim k As Long
   Dim inx As Long
   Dim Cnt As Long
   Dim Width As Long
   Dim DETAIL_FORMAT As String

   Operate = False

   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_SRH_MARGINTOP
      .MarginBottom = G_SRH_MARGINBOTTOM
      .MarginLeft = G_SRH_MARGINLEFT
      .MarginRight = G_SRH_MARGINRIGHT
      flaglastrec = False
      .StartDoc

      .FontName = G_SRH_FONTNAMEDETAIL
      .FontSize = G_SRH_FONTSIZEDETAIL
      .FontBold = G_SRH_FONTBOLDDETAIL


       StartY = mVSP.currentY
       lngTextHeight = mVSP.currentY - StartY   ' เก็บความสูงของ text
      .TableBorder = tbAll

      '============================== SET FORMAT DATA ==============================
      
      For j = 0 To mCgrdArray.ColumnCount - 1
         If mCgrdArray(mCgrdArray.ItemCount, j) <> "" Then
            Cnt = Cnt + 1
         End If
      Next j

      DETAIL_FORMAT = "^7|^9"

      Width = 100 - (7 + 9 + (Cnt * 6))
      DETAIL_FORMAT = DETAIL_FORMAT & "|<" & Width & "|^9"

      For k = 1 To Cnt - 4
         DETAIL_FORMAT = DETAIL_FORMAT & "|>17"
      Next k
      DETAIL_FORMAT = DETAIL_FORMAT & ";"

      '============================== WRITE DATA ==============================

      For i = 1 To mCgrdArray.ItemCount - 1
        
         strprint = ""
         For inx = 0 To mCgrdArray.ColumnCount - 1
         
            If inx <> mCgrdArray.ColumnCount - 1 Then
               strprint = strprint & mCgrdArray(i, inx) & "|"
            Else
               strprint = strprint & mCgrdArray(i, inx)
            End If

         Next inx

         Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol())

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

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String
Dim mfontsize As Long

   mfontsize = mVSP.FontSize
   mVSP.FontName = G_SRH_FONTNAMEBOTTOM
   mVSP.FontSize = G_SRH_FONTSIZEBOTTOM
   mVSP.FontBold = G_SRH_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
'   mVSP.currentY = mVSP.PageHeight - (mVSP.MarginBottom + lngTextHeight)
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.FontSize = mfontsize
   mVSP.currentX = XX
   mVSP.currentY = yy


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Sub print_condition()
On Error GoTo ErrHandle
Dim strprintcon As String
Dim pCol() As Long
Dim strFormat As String

   strFormat = "<100|;"
   strprintcon = "เงื่อนไข : "

   If frmEMSS189.txtYear.Text <> "" Then
      BudgetYear = frmEMSS189.txtYear.Text
      strprintcon = strprintcon & " ปีงบประมาณ " & BudgetYear & ","
   End If
      
   If frmEMSS189.cboType.listindex <> -1 Then
      cboType = frmEMSS189.cboType.Text
      strprintcon = strprintcon & " ประเภท " & cboType & ","
   End If


   If frmEMSS189.txtEngId_From.Text <> "" And frmEMSS189.txtEngId_To.Text <> "" And frmEMSS189.txtEngId_From.Text <> frmEMSS189.txtEngId_To.Text Then
      txtEngId_From = frmEMSS189.txtEngId_From.Text
      txtEngName_from = frmEMSS189.txtEngName_from.Text
      txtEngId_To = frmEMSS189.txtEngId_To.Text
      txtEngName_to = frmEMSS189.txtEngName_to.Text
      strprintcon = strprintcon & " รหัสเครื่องจักรกล " & txtEngId_From & " " & txtEngName_from
      strprintcon = strprintcon & " ถึง " & txtEngId_To & " " & txtEngName_to & ","
   ElseIf frmEMSS189.txtEngId_From.Text <> "" Then
      txtEngId_From = frmEMSS189.txtEngId_From.Text
      txtEngName_from = frmEMSS189.txtEngName_from.Text
      strprintcon = strprintcon & " รหัสเครื่องจักรกล " & txtEngId_From & " " & txtEngName_from & ","
   End If
   
   If frmEMSS189.txtRentCode_From.Text <> "" And frmEMSS189.txtRentCode_To.Text <> "" And frmEMSS189.txtRentCode_From.Text <> frmEMSS189.txtRentCode_To.Text Then
      txtRentGroupCode_From = frmEMSS189.txtRentCode_From.Text
      txtRentGroupName_From = frmEMSS189.txtRentName_From.Text
      txtRentGroupCode_To = frmEMSS189.txtRentCode_To.Text
      txtRentGroupName_To = frmEMSS189.txtRentName_To.Text
      strprintcon = strprintcon & " กลุ่มเครื่องจักรกล " & txtRentGroupCode_From & " " & txtRentGroupName_From
      strprintcon = strprintcon & " ถึง " & txtRentGroupCode_To & " " & txtRentGroupName_To & ","
   ElseIf frmEMSS189.txtRentCode_From.Text <> "" Then
      txtRentGroupCode_From = frmEMSS189.txtRentCode_From.Text
      txtRentGroupName_From = frmEMSS189.txtRentName_From.Text
      strprintcon = strprintcon & " กลุ่มเครื่องจักรกล " & txtRentGroupCode_From & " " & txtRentGroupName_From & ","
   End If
   
   If frmEMSS189.txtOrgName_From.Text <> "" And frmEMSS189.txtOrgName_To.Text <> "" And frmEMSS189.txtOrgName_From.Text <> frmEMSS189.txtOrgName_To.Text Then
      mskOrgid_from = frmEMSS189.mskOrgid_from.Text
      txtOrgName_From = frmEMSS189.txtOrgName_From.Text
      mskOrgid_To = frmEMSS189.mskOrgid_To.Text
      txtOrgName_To = frmEMSS189.txtOrgName_To.Text
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลต้นสังกัด " & mskOrgid_from & " " & txtOrgName_From
      strprintcon = strprintcon & " ถึง " & mskOrgid_To & " " & txtOrgName_To & ","
   ElseIf frmEMSS189.txtOrgName_From.Text <> "" Then
      mskOrgid_from = frmEMSS189.mskOrgid_from.Text
      txtOrgName_From = frmEMSS189.txtOrgName_From.Text
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลต้นสังกัด " & mskOrgid_from & " " & txtOrgName_From & ","
   End If


   If Right$(strprintcon, 1) = "," Then strprintcon = Left$(strprintcon, Len(strprintcon) - 1)
   strprintcon = strprintcon & "|"
   Call mVSP.AddTable(strFormat, "", strprintcon, pCol())

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub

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
   Set mCgrdArray = Nothing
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
   Set mCgrdArray = RHS
   mCgrdArray.init (CONST_COL_COUNT)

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

   'Set mcgrdArray = New CgrdArray
   If Not Operate(Errcode) Then
      Previews = False
   Else
      Previews = True
   End If


   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(Errcode)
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
   Dim pCol() As Long
   Dim strprint As String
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

      .TableBorder = tbNone
'       ' ROW 1
'      .FontName = G_SRH_FONTNAMETOP
'      .FontSize = G_SRH_FONTSIZETOP
'      .FontBold = G_SRH_FONTBOLDTOP
'      .TextAlign = taCenterTop
'      .Text = TITLE_NAME
'      .FontName = G_SRH_FONTNAMEPAGEDATE
'      .FontSize = G_SRH_FONTSIZEPAGEDATE
'      .FontBold = G_SRH_FONTBOLDPAGEDATE
'      .TextAlign = taRightTop
'      .Text = "หน้าที่ : " & .CurrentPage & vbCrLf
''
''       ' ROW 2
'      .FontName = G_SRH_FONTNAMETOP
'      .FontSize = G_SRH_FONTSIZETOP
'      .FontBold = G_SRH_FONTBOLDTOP
'      .TextAlign = taCenterTop
''      .Text = TITLE_NAME2
'      .Text = gCurrBudgetEquipDesc
'      .TextAlign = taRightTop
'      .FontName = G_SRH_FONTNAMEPAGEDATE
'      .FontSize = G_SRH_FONTSIZEPAGEDATE
'      .FontBold = G_SRH_FONTBOLDPAGEDATE
'      strDate = Left$(GetServerUserDate(True), 16)
'      .Text = "วันที่พิมพ์ : " & strDate & vbCrLf
'
'
'      .FontBold = False
      mOverleyY = .currentY
      strDate = GetServerUserDate(True)
      Call modUtil.PrintHeaderGlobal(mVSP, TITLE_NAME, gCurrBudgetEquipDesc, strDate)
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
