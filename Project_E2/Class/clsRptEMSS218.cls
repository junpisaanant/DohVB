VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS218"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSS218"
Private Const SCREEN_ID = "EMSS218"
Private Const TITLE_NAME = "สืบค้นการเช่าเครื่องจักรกล"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT = "<15|^60|>25;"
Private Const COLUMN_FORMAT = "^5|^8|^18|^18|^11|^11|^8|^8|^17|^8;"
Private Const DETAIL_FORMAT = "^5|^8|<18|<18|<11|<11|^8|^8|<17|>8;"
      
Private Const CONST_COUNT = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_RENT_ORG_NAME = 2
Private Const CONST_OWNER_ORG_NAME = 3
Private Const CONST_DOC_NO = 4
Private Const CONST_RATE_DOC_NO = 5
Private Const CONST_CON_EFF_DATE = 6
Private Const CONST_CON_END_DATE = 7
Private Const CONST_RENT_ORG_NAME_CON = 8
Private Const CONST_RENT_AMT = 9
Private Const CONST_COL_COUNT = 10

Private mcgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private lngTextHeight As Long
Private flaglastrec As Boolean

Dim mOrgCodeFrom As String
Dim mOrgNameFrom As String
Dim mOrgCodeTo As String
Dim mOrgNameTo As String
Dim mEqTypeCodeFrom As String
Dim mEqTypeNameFrom As String
Dim mEqTypeCodeTo As String
Dim mEqTypeNameTo As String
Dim mRentGroupCodeFrom As String
Dim mRentGroupNameFrom As String
Dim mRentGroupCodeTo As String
Dim mRentGroupNameTo As String
Dim mOwnOrgCodeFrom As String
Dim mOwnOrgNameFrom As String
Dim mOwnOrgCodeTo As String
Dim mOwnOrgNameTo As String
Dim mDohNo As String
Dim mDateFrom As String
Dim mDateTo As String
Dim mMfgYear As String
Private mOverleyY As Double
Private mLock As clsLockUI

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
   mcgrdArray.init (CONST_COL_COUNT)
   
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
     
      If mvsp.SaveFile Then
        If Not mvsp.CancelPrintFile Then mvsp.CancelPrintFile = True
      End If
      
      If flaglastrec = True Then mvsp.CancelPrintFile = False
      
      Call printfooter
      
      If mvsp.SaveFile Then
         If mvsp.CancelPrintFile Then mvsp.CancelPrintFile = False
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
   With mvsp
   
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
'      strDate = GetServerUserDate(True)
'      .Text = "วันที่พิมพ์ : " & strDate & vbCrLf
'
'
'      .FontBold = False

      Call modUtil.PrintHeaderGlobal(mvsp, TITLE_NAME, gCurrBudgetEquipDesc, strDate)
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

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   mvsp.FontName = G_SRH_FONTNAMEHEADER
   mvsp.FontSize = G_SRH_FONTSIZEHEADER
   mvsp.FontBold = G_SRH_FONTBOLDHEADER
   
   sTableHead = "ลำดับที่|" & _
                "หมายเลข" & vbCrLf & "เครื่องจักรกล|" & _
                "ศูนย์เครื่องจักรกลผู้ให้เช่า|" & _
                "ศูนย์เครื่องจักรกลต้นสังกัด|" & _
                "เลขที่สัญญาเช่า|" & _
                "บัญชีอัตราค่าเช่า|" & _
                "วันที่เริ่มเช่า|" & _
                "วันสิ้นสุด" & vbCrLf & "การเช่า|" & _
                "ผู้เช่า|" & _
                "ค่าเช่าตามสัญญา;"
   
   Call mvsp.AddTable(COLUMN_FORMAT, "", sTableHead, pcol())
   
   mvsp.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strPrint As String
Dim Row_Num As String
Dim pcol() As Long
Dim StartY As Long

   Operate = False
   
   With mvsp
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
      
       StartY = mvsp.currentY
       lngTextHeight = mvsp.currentY - StartY   ' เก็บความสูงของ text
      .TableBorder = tbAll
      
      For i = 1 To mcgrdArray.ItemCount
         strPrint = mcgrdArray(i, CONST_COUNT) & "|" & _
                    mcgrdArray(i, CONST_DOH_NO) & "|" & _
                    mcgrdArray(i, CONST_RENT_ORG_NAME) & "|" & _
                    mcgrdArray(i, CONST_OWNER_ORG_NAME) & "|" & _
                    mcgrdArray(i, CONST_DOC_NO) & "|" & _
                    mcgrdArray(i, CONST_RATE_DOC_NO) & "|" & _
                    mcgrdArray(i, CONST_CON_EFF_DATE) & "|" & _
                    mcgrdArray(i, CONST_CON_END_DATE) & "|" & _
                    mcgrdArray(i, CONST_RENT_ORG_NAME_CON) & "|" & _
                    mcgrdArray(i, CONST_RENT_AMT)

         Call mvsp.AddTable_MAdj(DETAIL_FORMAT, strPrint, pcol(), "||||||||0.95|")
      Next i
      flaglastrec = True

      .EndDoc
      Call modUtil.PrintOverlayPageNo(mvsp, , mOverleyY)
      .TableBorder = tbNone
   
   End With


   Operate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function


Private Sub printfooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pcol() As Long
Dim strPrint  As String
Dim mfontsize As Long
   
   mfontsize = mvsp.FontSize
   mvsp.FontName = G_SRH_FONTNAMEBOTTOM
   mvsp.FontSize = G_SRH_FONTSIZEBOTTOM
   mvsp.FontBold = G_SRH_FONTBOLDBOTTOM
   yy = mvsp.currentY
   XX = mvsp.currentX
   mvsp.currentX = mvsp.MarginLeft
   mvsp.currentY = mvsp.PageHeight - mvsp.MarginBottom + 50
'   mVSP.currentY = mVSP.PageHeight - (mVSP.MarginBottom + lngTextHeight)
   mvsp.DrawLine mvsp.MarginLeft, mvsp.currentY, mvsp.PageWidth - mvsp.MarginRight, mvsp.currentY
   mvsp.TextAlign = taLeftMiddle
   mvsp.Text = "รหัสรายงาน : " & SCREEN_ID
   mvsp.TextAlign = taCenterMiddle
   mvsp.Text = "กรมทางหลวง"
   mvsp.TextAlign = taRightMiddle
   mvsp.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.ORG_CODE & "-" & gUser.Org_SubCode & ")"
   mvsp.FontSize = mfontsize
   mvsp.currentX = XX
   mvsp.currentY = yy
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Sub print_condition()
On Error GoTo ErrHandle

Dim strprintcon As String
Dim pcol() As Long
Dim strFormat As String
Dim mORG_NAME As String

   strFormat = "<100|;"
   strprintcon = "เงื่อนไข : "
   

   
   If frmEMSS218.mskOrg(0).Text <> gConstOrgFormat And _
      frmEMSS218.mskOrg(1).Text <> gConstOrgFormat And frmEMSS218.mskOrg(0).Text <> frmEMSS218.mskOrg(1).Text Then
      mOrgCodeFrom = Trim$(frmEMSS218.mskOrg(0).Text)
      mOrgNameFrom = Trim$(frmEMSS218.txtOrg(0).Text)
      mOrgCodeTo = Trim$(frmEMSS218.mskOrg(1).Text)
      mOrgNameTo = Trim$(frmEMSS218.txtOrg(1).Text)
      strprintcon = strprintcon & frmEMSS218.lblFrRentOrg.Caption & " " & mOrgCodeFrom & "  " & mOrgNameFrom & " " & _
                                                        frmEMSS218.lblToRentOrg.Caption & " " & mOrgCodeTo & "  " & mOrgNameTo & " ,"
   ElseIf frmEMSS218.mskOrg(0).Text <> gConstOrgFormat _
               Then
      mOrgCodeFrom = Trim$(frmEMSS218.mskOrg(0).Text)
      mOrgNameFrom = Trim$(frmEMSS218.txtOrg(0).Text)
      strprintcon = strprintcon & frmEMSS218.lblFrRentOrg.Caption & " " & mOrgCodeFrom & " " & mOrgNameFrom & " ,"
   End If

   If Len(Trim$(frmEMSS218.txtFromEqTypeCode.Text)) > 0 And _
      Len(Trim$(frmEMSS218.txtToEqTypeCode.Text)) > 0 And frmEMSS218.txtFromEqTypeCode.Text <> frmEMSS218.txtToEqTypeCode.Text Then
      mEqTypeCodeFrom = Trim$(frmEMSS218.txtFromEqTypeCode.Text)
      mEqTypeNameFrom = Trim$(frmEMSS218.txtFromEqTypeName.Text)
      mEqTypeCodeTo = Trim$(frmEMSS218.txtToEqTypeCode.Text)
      mEqTypeNameTo = Trim$(frmEMSS218.txtToEqTypeName.Text)
      strprintcon = strprintcon & frmEMSS218.lblEqTypeFrom.Caption & " " & mEqTypeCodeFrom & " " & mEqTypeNameFrom & " " & _
                                                        frmEMSS218.lblEqTypeTo.Caption & " " & mEqTypeCodeTo & "  " & mEqTypeNameTo & " ,"
   ElseIf Len(Trim$(frmEMSS218.txtFromEqTypeCode.Text)) > 0 _
               Then
      mEqTypeCodeFrom = Trim$(frmEMSS218.txtFromEqTypeCode.Text)
      mEqTypeNameFrom = Trim$(frmEMSS218.txtFromEqTypeName.Text)
      strprintcon = strprintcon & frmEMSS218.lblEqTypeFrom.Caption & " " & mEqTypeCodeFrom & " " & mEqTypeNameFrom & " ,"
   End If
   
   If Len(Trim$(frmEMSS218.txtFromRentGroupCode.Text)) > 0 And _
      Len(Trim$(frmEMSS218.txtToRentGroupCode.Text)) > 0 And frmEMSS218.txtFromRentGroupCode.Text <> frmEMSS218.txtToRentGroupCode.Text Then
      mRentGroupCodeFrom = Trim$(frmEMSS218.txtFromRentGroupCode.Text)
      mRentGroupNameFrom = Trim$(frmEMSS218.txtFromRentGroupName.Text)
      mRentGroupCodeTo = Trim$(frmEMSS218.txtToRentGroupCode.Text)
      mRentGroupNameTo = Trim$(frmEMSS218.txtToRentGroupName.Text)
      strprintcon = strprintcon & frmEMSS218.lblFrRentGroup.Caption & " " & mRentGroupCodeFrom & " " & mRentGroupNameFrom & " " & _
                                                        frmEMSS218.lblToRentGroup.Caption & " " & mRentGroupCodeTo & " " & mRentGroupNameTo & " ,"
   ElseIf Len(Trim$(frmEMSS218.txtFromRentGroupCode.Text)) > 0 _
               Then
      mRentGroupCodeFrom = Trim$(frmEMSS218.txtFromRentGroupCode.Text)
      mRentGroupNameFrom = Trim$(frmEMSS218.txtFromRentGroupName.Text)
      strprintcon = strprintcon & frmEMSS218.lblFrRentGroup.Caption & " " & mRentGroupCodeFrom & " " & mRentGroupNameFrom & " ,"
   End If
   
   
   If frmEMSS218.mskFromOrgCode.Text <> gConstOrgFormat And _
      frmEMSS218.mskToOrgCode.Text <> gConstOrgFormat And frmEMSS218.mskToOrgCode.Text <> frmEMSS218.mskFromOrgCode.Text Then
      mOwnOrgCodeFrom = Trim$(frmEMSS218.mskFromOrgCode.Text)
      mOwnOrgNameFrom = Trim$(frmEMSS218.txtFromOrgName.Text)
      mOwnOrgCodeTo = Trim$(frmEMSS218.mskToOrgCode.Text)
      mOwnOrgNameTo = Trim$(frmEMSS218.txtToOrgName.Text)
      strprintcon = strprintcon & frmEMSS218.lblFrOwnOrg.Caption & " " & mOwnOrgCodeFrom & "  " & mOwnOrgNameFrom & " " & _
                                                        frmEMSS218.lblToOwnOrg.Caption & " " & mOwnOrgCodeTo & "  " & mOwnOrgNameTo & " ,"
   ElseIf frmEMSS218.mskFromOrgCode.Text <> gConstOrgFormat _
      Then
      mOwnOrgCodeFrom = Trim$(frmEMSS218.mskFromOrgCode.Text)
      mOwnOrgNameFrom = Trim$(frmEMSS218.txtFromOrgName.Text)
      strprintcon = strprintcon & frmEMSS218.lblFrOwnOrg.Caption & " " & mOwnOrgCodeFrom & " " & mOwnOrgNameFrom & " ,"
   End If
   
   If Trim$(frmEMSS218.mskDohNo.Text) <> gConstMachineFormat8 And Trim$(frmEMSS218.mskDohNo.Text) <> gConstMachineFormat9 Then
      mDohNo = Trim$(frmEMSS218.mskDohNo.Text)
      strprintcon = strprintcon & frmEMSS218.lblDohNo.Caption & " " & mDohNo & " ,"
   End If

   If Trim$(frmEMSS218.mskDate(0).Text) <> gConstMskDate And _
      Trim$(frmEMSS218.mskDate(1).Text) <> gConstMskDate And frmEMSS218.mskDate(0).Text <> frmEMSS218.mskDate(1).Text Then
      mDateFrom = Trim$(frmEMSS218.mskDate(0).Text)
      mDateTo = Trim$(frmEMSS218.mskDate(1).Text)
      strprintcon = strprintcon & frmEMSS218.lblFrConEffDate.Caption & " " & mDateFrom & " " & _
                                                        frmEMSS218.lblToConEffDate.Caption & " " & mDateTo & " ,"
   ElseIf Trim$(frmEMSS218.mskDate(0).Text) <> gConstMskDate _
      Then
      mDateFrom = Trim$(frmEMSS218.mskDate(0).Text)
      strprintcon = strprintcon & frmEMSS218.lblFrConEffDate.Caption & " " & mDateFrom & " ,"
   End If

   If Trim$(frmEMSS218.txtMfgYear.Text) <> "" Then
      mMfgYear = Trim$(frmEMSS218.txtMfgYear.Text)
      strprintcon = strprintcon & frmEMSS218.lblMfgYear.Caption & " " & mMfgYear
   End If

   If Right$(strprintcon, 1) = " ," Then strprintcon = Left$(strprintcon, Len(strprintcon) - 1)
   
   strprintcon = strprintcon & "|"
   Call mvsp.AddTable_MAdj(strFormat, strprintcon, pcol(), "0.97")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub















