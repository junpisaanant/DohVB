VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS267"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSS267"
Private Const SCREEN_ID = "EMSS267"
Private Const TITLE_NAME = "สืบค้นเครื่องจักรกลสถานะว่าง รายวัน/รายชั่วโมง"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"

Private Const COLUMN_FORMAT  As String = "^2|^5|^6|^7|^7|^3|;"
Private Const DETAIL_FORMAT  As String = "^2|^5|<6|<7|<7|^3|;"

Private Const CONST_COL_COUNT = 6
Private Const CONST_DOH_NO = 1
Private Const CONST_RENT_GROUP = 2
Private Const CONST_ORG = 3
Private Const CONST_EQ_IND = 4
Private Const CONST_DOH_DATE = 5

Private mcgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private lngTextHeight As Long
Private flaglastrec As Boolean

Private mOrgCodeFrom As String
Private mOrgNameFrom As String
Private mOrgCodeTo As String
Private mOrgNameTo As String
Private mEqTypeCodeFrom As String
Private mEqTypeNameFrom As String
Private mEqTypeCodeTo As String
Private mEqTypeNameTo As String
Private mRentGroupCodeFrom As String
Private mRentGroupNameFrom As String
Private mRentGroupCodeTo As String
Private mRentGroupNameTo As String
Private mDohNo As String
Private mMfgYear As String
Private mRentType As String
Private mDateFrom As String
Private mDateTo As String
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

Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(ErrCode As Long) As Boolean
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

Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

   'Set mcgrdArray = New CgrdArray
   If Not Operate(ErrCode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(ErrCode)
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
      
      Call printfooter
      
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
   sTableHead = "ลำดับที่|หมายเลขเครื่องจักรกล|กลุ่มเครื่องจักรกล|ศูนย์เครื่องจักรกลต้นสังกัด|สภาพเครื่องจักรกล|วันที่ว่าง|;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pcol())
   
   mVSP.TableBorder = tbNone
  
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetData(ErrCode As Long) As Boolean
On Error GoTo ErrHandle


'Dim i As Long
'Dim strprint As String
'Dim Row_Num As String
'Dim pcol() As Long
'Dim StartY As Long
'
'   GetData = False
'
'   With mVSP
'      .Orientation = C_ORIENTATION
'      .MarginTop = G_SRH_MARGINTOP
'      .MarginBottom = G_SRH_MARGINBOTTOM
'      .MarginLeft = G_SRH_MARGINLEFT
'      .MarginRight = G_SRH_MARGINRIGHT
'      flagLastRec = False
'      .StartDoc
'
'      .FontName = G_SRH_FONTNAMEDETAIL
'      .FontSize = G_SRH_FONTSIZEDETAIL
'      .FontBold = G_SRH_FONTBOLDDETAIL
'
'
'       StartY = mVSP.currentY
'       lngTextHeight = mVSP.currentY - StartY   ' เก็บความสูงของ text
'      .TableBorder = tbAll
'
'      For i = 1 To mcgrdArray.ItemCount
'         Row_Num = i
'         strprint = Row_Num & "|" & _
'                     mcgrdArray(i, CONST_DOH_NO) & "|  " & _
'                     mcgrdArray(i, CONST_LICENSE_NUM) & "|  " & _
'                     mcgrdArray(i, CONST_CHASSIS_NUM) & "|  " & _
'                     mcgrdArray(i, CONST_ENGINE_CUR_NUM) & "|  " & _
'                     mcgrdArray(i, CONST_ENGINE_NUM) & "|  " & _
'                     mcgrdArray(i, CONST_EQ_MAKE_NAME) & "|  " & _
'                     mcgrdArray(i, CONST_EQ_MODEL_NAME) & "|  " & _
'                     mcgrdArray(i, CONST_ORG_NAME) & ""
'
'
'         Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pcol())
'
'      Next i
'      flagLastRec = True
'
'      .EndDoc
'      .TableBorder = tbNone
'
'   End With
   
   
'   GetData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Private Function Operate(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim Row_Num As String
Dim pcol() As Long
Dim startY As Long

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
      
      
       startY = mVSP.currentY
       lngTextHeight = mVSP.currentY - startY   ' เก็บความสูงของ text
      .TableBorder = tbAll
      
      For i = 1 To mcgrdArray.ItemCount
         strprint = CStr(i) & "|" & _
                    mcgrdArray(i, CONST_DOH_NO) & "|" & _
                    mcgrdArray(i, CONST_RENT_GROUP) & "|" & _
                    mcgrdArray(i, CONST_ORG) & "|" & _
                    mcgrdArray(i, CONST_EQ_IND) & "|" & _
                    mcgrdArray(i, CONST_DOH_DATE) & ""
                    
         Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pcol())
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


Private Sub printfooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pcol() As Long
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
Dim pcol() As Long
Dim strFormat As String

   strFormat = "<100|;"
   strprintcon = "เงื่อนไข : "
   
   If frmEMSS267.mskOrg(0).Text <> gConstOrgFormat And _
      frmEMSS267.mskOrg(1).Text <> gConstOrgFormat And frmEMSS267.mskOrg(0).Text <> frmEMSS267.mskOrg(1).Text Then
      mOrgCodeFrom = Trim$(frmEMSS267.mskOrg(0).Text)
      mOrgNameFrom = Trim$(frmEMSS267.txtOrg(0).Text)
      mOrgCodeTo = Trim$(frmEMSS267.mskOrg(1).Text)
      mOrgNameTo = Trim$(frmEMSS267.txtOrg(1).Text)
      strprintcon = strprintcon & frmEMSS267.lblFrRentOrg.Caption & " " & mOrgCodeFrom & "  " & mOrgNameFrom & " " & _
                                                        frmEMSS267.lblToRentOrg.Caption & " " & mOrgCodeTo & "  " & mOrgNameTo & " ,"
   ElseIf frmEMSS267.mskOrg(0).Text <> gConstOrgFormat _
               Then
      mOrgCodeFrom = Trim$(frmEMSS267.mskOrg(0).Text)
      mOrgNameFrom = Trim$(frmEMSS267.txtOrg(0).Text)
      strprintcon = strprintcon & frmEMSS267.lblFrRentOrg.Caption & " " & mOrgCodeFrom & " " & mOrgNameFrom & " ,"
   End If
   
   If Len(Trim$(frmEMSS267.txtFromEqTypeCode.Text)) > 0 And _
      Len(Trim$(frmEMSS267.txtToEqTypeCode.Text)) > 0 And frmEMSS267.txtToEqTypeCode.Text <> frmEMSS267.txtFromEqTypeCode.Text Then
      mEqTypeCodeFrom = Trim$(frmEMSS267.txtFromEqTypeCode.Text)
      mEqTypeNameFrom = Trim$(frmEMSS267.txtFromEqTypeName.Text)
      mEqTypeCodeTo = Trim$(frmEMSS267.txtToEqTypeCode.Text)
      mEqTypeNameTo = Trim$(frmEMSS267.txtToEqTypeName.Text)
      strprintcon = strprintcon & " " & frmEMSS267.lblEqTypeFrom.Caption & " " & mEqTypeCodeFrom & " " & mEqTypeNameFrom & " " & _
                                                        frmEMSS267.lblEqTypeTo.Caption & " " & mEqTypeCodeTo & "  " & mEqTypeNameTo & " ,"
   ElseIf Len(Trim$(frmEMSS267.txtFromEqTypeCode.Text)) > 0 _
               Then
      mEqTypeCodeFrom = Trim$(frmEMSS267.txtFromEqTypeCode.Text)
      mEqTypeNameFrom = Trim$(frmEMSS267.txtFromEqTypeName.Text)
      strprintcon = strprintcon & " " & frmEMSS267.lblEqTypeFrom.Caption & " " & mEqTypeCodeFrom & " " & mEqTypeNameFrom & " ,"
   End If
   
   If Len(Trim$(frmEMSS267.txtFromRentGroupCode.Text)) > 0 And _
      Len(Trim$(frmEMSS267.txtToRentGroupCode.Text)) > 0 And frmEMSS267.txtFromRentGroupCode.Text <> frmEMSS267.txtToRentGroupCode.Text Then
      mRentGroupCodeFrom = Trim$(frmEMSS267.txtFromRentGroupCode.Text)
      mRentGroupNameFrom = Trim$(frmEMSS267.txtFromRentGroupName.Text)
      mRentGroupCodeTo = Trim$(frmEMSS267.txtToRentGroupCode.Text)
      mRentGroupNameTo = Trim$(frmEMSS267.txtToRentGroupName.Text)
      strprintcon = strprintcon & " " & frmEMSS267.lblFrRentGroup.Caption & " " & mRentGroupCodeFrom & " " & mRentGroupNameFrom & " " & _
                                                        frmEMSS267.lblToRentGroup.Caption & " " & mRentGroupCodeTo & " " & mRentGroupNameTo & " ,"
   ElseIf Len(Trim$(frmEMSS267.txtFromRentGroupCode.Text)) > 0 _
      Then
      mRentGroupCodeFrom = Trim$(frmEMSS267.txtFromRentGroupCode.Text)
      mRentGroupNameFrom = Trim$(frmEMSS267.txtFromRentGroupName.Text)
      strprintcon = strprintcon & " " & frmEMSS267.lblFrRentGroup.Caption & " " & mRentGroupCodeFrom & " " & mRentGroupNameFrom & " ,"
   End If
   
   If Trim$(frmEMSS267.mskDohNo.Text) <> gConstMachineFormat8 And Trim$(frmEMSS267.mskDohNo.Text) <> gConstMachineFormat9 Then
      mDohNo = Trim$(frmEMSS267.mskDohNo.Text)
      strprintcon = strprintcon & " " & frmEMSS267.lblDohNo.Caption & " " & mDohNo
   End If
   
   If Trim$(frmEMSS267.txtMfgYear.Text) <> "" Then
      mMfgYear = Trim$(frmEMSS267.txtMfgYear.Text)
      strprintcon = strprintcon & " " & frmEMSS267.lblMfgYear.Caption & " " & mMfgYear & " ,"
   End If
   
   If frmEMSS267.rdb(0).value = True Then
      mRentType = "รายวัน"
      mDateFrom = Trim$(frmEMSS267.mskDate(0).Text)
      mDateTo = Trim$(frmEMSS267.mskDate(1).Text)
      If mDateFrom <> mDateTo Then
         strprintcon = strprintcon & " " & mRentType & " " & frmEMSS267.lblFromDate.Caption & " " & mDateFrom & " " & _
                               frmEMSS267.lblToDate.Caption & " " & mDateTo & " ,"
      Else
         strprintcon = strprintcon & " " & mRentType & " " & frmEMSS267.lblFromDate.Caption & " " & mDateFrom & " ,"
      End If
   ElseIf frmEMSS267.rdb(1).value = True Then
      mRentType = "รายชั่วโมง"
      mDateFrom = Trim$(frmEMSS267.mskDate(0).Text)
      mDateTo = Trim$(frmEMSS267.mskDate(1).Text)
      If mDateFrom <> mDateTo Then
         strprintcon = strprintcon & " " & mRentType & " " & frmEMSS267.lblFromDate.Caption & " " & mDateFrom & " " & _
                               frmEMSS267.lblToDate.Caption & " " & mDateTo & " ,"
      Else
         strprintcon = strprintcon & " " & mRentType & " " & frmEMSS267.lblFromDate.Caption & " " & mDateFrom & " ,"
      End If
      
   End If
   
   If Right$(strprintcon, 1) = "," Then strprintcon = Left$(strprintcon, Len(strprintcon) - 1)
   strprintcon = strprintcon & "|"
   Call mVSP.AddTable(strFormat, "", strprintcon, pcol())
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub
