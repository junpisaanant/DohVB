VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS213"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSS213"
Private Const SCREEN_ID = "EMSS213"
Private Const TITLE_NAME = "สืบค้นการขอเช่าเครื่องจักรกล"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"

'Private Const COLUMN_FORMAT  As String = "^3|^4|^5|^4|^7|^6|^6|^4|^4|^8|^5|^3|^4|^4;"
'Private Const DETAIL_FORMAT  As String = "^3|^4|^5|^4|<7|<6|<6|^4|^4|<8|<5|<3|^4|<4;"

'Private Const CONST_COL_COUNT = 15
'Private Const CONST_COUNT = 0           'Enable
'Private Const CONST_RENT_TYPE = 1           'Enable
'Private Const CONST_DOH_NO = 2          'Enable
'Private Const CONST_EQ_TYPE_CODE = 3    'Enable
'Private Const CONST_EQ_TYPE_NAME = 4   'Enable
'Private Const CONST_RENT_GROUP_NAME = 5 'Enable
'Private Const CONST_EQ_IND_DESC = 6     'Enable
'Private Const CONST_CON_EFF_DATE = 7    'Enable
'Private Const CONST_CON_END_DATE = 8    'Enable
'Private Const CONST_RENT_ORG_NAME = 9   'Enable
'Private Const CONST_DOC_NO = 10          'Enable
'Private Const CONST_RENT_STATUS = 11    'Enable
'Private Const CONST_FLAG_APPR = 12      'Enable
'Private Const CONST_RENT_COND_NAME = 13 'Enable
'Private Const CONST_CON_EXP_DATE = 14

Private Const CONST_COUNT = 0
Private Const CONST_RENT_TYPE = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_EQ_TYPE_CODE = 3
Private Const CONST_EQ_TYPE_NAME = 4
Private Const CONST_RATE_DOC_NO = 5
Private Const CONST_RENT_GROUP_NAME = 6
Private Const CONST_EQ_IND_DESC = 7
Private Const CONST_CON_EFF_DATE = 8
Private Const CONST_CON_END_DATE = 9
Private Const CONST_RENT_ORG_NAME = 10
Private Const CONST_DOC_NO = 11
Private Const CONST_RENT_STATUS = 12
Private Const CONST_FLAG_APPR = 13
Private Const CONST_RENT_COND_NAME = 14
Private Const CONST_COL_COUNT = 15

Private mcgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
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
Private mFlagAppr As String
Private mConEffDateFrom As String
Private mConEffDateTo As String
Private mRentType As String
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
Dim sHead As String

   'sHead = "^30|^40|^70|^35|^95|^85|^80|^60|^60|^90|^80|^50|^40|^45;"
   'sHead = "^30|^40|^65|^35|^95|^85|^80|^60|^60|^90|^80|^55|^40|^45;"
   sHead = "^30|^42|^65|^33|^95|^85|^80|^75|^59|^59|^85|^76|^35|^41|^45;"
   
   If Not mblnPrintHeader Then Exit Sub

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   mvsp.FontName = G_SRH_FONTNAMEHEADER
   mvsp.FontSize = G_SRH_FONTSIZEHEADER
   mvsp.FontBold = G_SRH_FONTBOLDHEADER
   sTableHead = "ลำดับ" & vbCrLf & "ที่|ประเภท|หมายเลข" & vbCrLf & "เครื่องจักรกล|รหัสเครื่องจักรกล|ชื่อเครื่องจักรกล|บัญชีอัตราค่าเช่า|กลุ่มเครื่องจักรกล|สภาพ|วันที่เริ่ม" & vbCrLf & "เช่า/ใช้|วันสิ้นสุด" & vbCrLf & "การเช่า/ใช้|ศูนย์เครื่องจักรกลผู้ให้เช่าในสัญญา" & vbCrLf & "/ให้ใช้|เลขที่สัญญา" & vbCrLf & "เช่า/ขอใช้|ให้เช่า/ใช้|การ" & vbCrLf & "อนุมัติ|คิดค่าเช่า;"
   
   Call mvsp.AddTable(sHead, "", sTableHead, pcol())
   
   mvsp.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetData(errcode As Long) As Boolean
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


Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strPrint As String
Dim Row_Num As String
Dim pcol() As Long
Dim StartY As Long
Dim sDetail As String

   'sDetail = "^30|^40|^70|^35|<95|<85|<80|^60|^60|<90|<80|<50|^40|<45;"
   'sDetail = "^30|^40|^65|^35|<95|<85|<80|<75|^55|^55|<85|<80|^35|<45;"
   'sDetail = "^30|^40|^65|^35|<95|<85|<80|<75|^57|^57|<85|<76|^35|^10|^10;"
   'sDetail = "^30|^40|^65|^35|^95|^85|^80|^75|^57|^57|^85|^76|^35|^45|^45;"
   sDetail = "^30|^42|^65|^33|<95|<85|<80|<75|^59|^59|<85|<76|^35|^41|^45;"
   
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
                    mcgrdArray(i, CONST_RENT_TYPE) & "|" & _
                    mcgrdArray(i, CONST_DOH_NO) & "|" & _
                    mcgrdArray(i, CONST_EQ_TYPE_CODE) & "|" & _
                    mcgrdArray(i, CONST_EQ_TYPE_NAME) & "|" & _
                    mcgrdArray(i, CONST_RATE_DOC_NO) & "|" & _
                    mcgrdArray(i, CONST_RENT_GROUP_NAME) & "|" & _
                    mcgrdArray(i, CONST_EQ_IND_DESC) & "|" & _
                    mcgrdArray(i, CONST_CON_EFF_DATE) & "|" & _
                    mcgrdArray(i, CONST_CON_END_DATE) & "|" & _
                    mcgrdArray(i, CONST_RENT_ORG_NAME) & "|" & _
                    mcgrdArray(i, CONST_DOC_NO) & "|" & _
                    mcgrdArray(i, CONST_RENT_STATUS) & "|" & _
                    mcgrdArray(i, CONST_FLAG_APPR) & "|" & _
                    mcgrdArray(i, CONST_RENT_COND_NAME)
 
         'Call mVSP.AddTable_MAdj(sDetail, strprint, pCol(), "0|0|0|0|0|0|0|0|0|0|0|0|0|0.98")
         'Call mvsp.AddTable(sDetail, "", strPrint, pcol(), "0|0|0|0|0|0|0.5|0|0|0|0|0|0|0")
         Call mvsp.AddTable_MAdj(sDetail, strPrint, pcol(), "0|0|0|0|0.86|0.86|0.86|0|0|0|0|0|0|0|0")
   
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

   strFormat = "<100|;"
   strprintcon = "เงื่อนไข : "

   If frmEMSS213.mskOrg(0).Text <> gConstOrgFormat And frmEMSS213.mskOrg(1).Text <> gConstOrgFormat And frmEMSS213.mskOrg(1).Text <> frmEMSS213.mskOrg(0).Text Then
      mOrgCodeFrom = Trim$(frmEMSS213.mskOrg(0).Text)
      mOrgNameFrom = Trim$(frmEMSS213.txtOrg(0).Text)
      strprintcon = strprintcon & " รหัสศูนย์เครื่องจักรกล " & mOrgCodeFrom & " " & mOrgNameFrom
      mOrgCodeTo = Trim$(frmEMSS213.mskOrg(1).Text)
      mOrgNameTo = Trim$(frmEMSS213.txtOrg(1).Text)
      strprintcon = strprintcon & " ถึง " & mOrgCodeTo & " " & mOrgNameTo & ","
   ElseIf frmEMSS213.mskOrg(0).Text <> gConstOrgFormat Then
      mOrgCodeFrom = Trim$(frmEMSS213.mskOrg(0).Text)
      mOrgNameFrom = Trim$(frmEMSS213.txtOrg(0).Text)
      strprintcon = strprintcon & " รหัสศูนย์เครื่องจักรกล " & mOrgCodeFrom & " " & mOrgNameFrom
      strprintcon = strprintcon & ","
   End If

   If Len(Trim$(frmEMSS213.txtFromEqTypeCode.Text)) > 0 And Len(Trim$(frmEMSS213.txtToEqTypeCode.Text)) > 0 And frmEMSS213.txtFromEqTypeCode.Text <> frmEMSS213.txtToEqTypeCode.Text Then
      mEqTypeCodeFrom = Trim$(frmEMSS213.txtFromEqTypeCode.Text)
      mEqTypeNameFrom = Trim$(frmEMSS213.txtFromEqTypeName.Text)
      strprintcon = strprintcon & " รหัสเครื่องจักรกล " & mEqTypeCodeFrom & " " & mEqTypeNameFrom
      mEqTypeCodeTo = Trim$(frmEMSS213.txtToEqTypeCode.Text)
      mEqTypeNameTo = Trim$(frmEMSS213.txtToEqTypeName.Text)
      strprintcon = strprintcon & " ถึง " & mEqTypeCodeTo & " " & mEqTypeNameTo & ","
   ElseIf Len(Trim$(frmEMSS213.txtFromEqTypeCode.Text)) > 0 Then
      mEqTypeCodeFrom = Trim$(frmEMSS213.txtFromEqTypeCode.Text)
      mEqTypeNameFrom = Trim$(frmEMSS213.txtFromEqTypeName.Text)
      strprintcon = strprintcon & " รหัสเครื่องจักรกล " & mEqTypeCodeFrom & " " & mEqTypeNameFrom
      strprintcon = strprintcon & ","
   End If

   If Len(Trim$(frmEMSS213.txtFromRentGroupCode.Text)) > 0 And Len(Trim$(frmEMSS213.txtToRentGroupCode.Text)) > 0 And frmEMSS213.txtFromRentGroupCode.Text <> frmEMSS213.txtToRentGroupCode.Text Then
      mRentGroupCodeFrom = Trim$(frmEMSS213.txtFromRentGroupCode.Text)
      mRentGroupNameFrom = Trim$(frmEMSS213.txtFromRentGroupName.Text)
      strprintcon = strprintcon & " กลุ่มเครื่องจักรกล " & mRentGroupCodeFrom & " " & mRentGroupNameFrom
      mRentGroupCodeTo = Trim$(frmEMSS213.txtToRentGroupCode.Text)
      mRentGroupNameTo = Trim$(frmEMSS213.txtToRentGroupName.Text)
      strprintcon = strprintcon & " ถึง " & mRentGroupCodeTo & " " & mRentGroupNameTo & ","
   ElseIf Len(Trim$(frmEMSS213.txtFromRentGroupCode.Text)) > 0 Then
      mRentGroupCodeFrom = Trim$(frmEMSS213.txtFromRentGroupCode.Text)
      mRentGroupNameFrom = Trim$(frmEMSS213.txtFromRentGroupName.Text)
      strprintcon = strprintcon & " กลุ่มเครื่องจักรกล " & mRentGroupCodeFrom & " " & mRentGroupNameFrom
      strprintcon = strprintcon & ","
   End If

   If Trim$(frmEMSS213.mskDohNo.Text) <> gConstMachineFormat8 And Trim$(frmEMSS213.mskDohNo.Text) <> gConstMachineFormat9 Then
      mDohNo = Trim$(frmEMSS213.mskDohNo.Text)
      strprintcon = strprintcon & "หมายเลขเครื่องจักรกล " & mDohNo & " ,"
   End If

   If Trim$(frmEMSS213.txtMfgYear.Text) <> "" Then
      mMfgYear = Trim$(frmEMSS213.txtMfgYear.Text)
      strprintcon = strprintcon & "ปี ค.ศ. ที่ผลิต " & mMfgYear & " ,"
   End If

   
   If Trim$(frmEMSS213.cboFlagAppr.Text) <> "" Then
      mFlagAppr = Trim$(frmEMSS213.cboFlagAppr.Text)
      strprintcon = strprintcon & "การอนุมัติ " & mFlagAppr & " ,"
   End If

   If frmEMSS213.mskDate(0).Text <> gConstMskDate And frmEMSS213.mskDate(1).Text <> gConstMskDate And frmEMSS213.mskDate(0).Text <> frmEMSS213.mskDate(1).Text Then
      mConEffDateFrom = Trim$(frmEMSS213.mskDate(0).Text)
      strprintcon = strprintcon & " วันที่เริ่มเช่า " & mConEffDateFrom
      mConEffDateTo = Trim$(frmEMSS213.mskDate(1).Text)
      strprintcon = strprintcon & " ถึง " & mConEffDateTo & " ,"
   ElseIf Trim$(frmEMSS213.mskDate(0).Text) <> gConstMskDate Then
      mConEffDateFrom = Trim$(frmEMSS213.mskDate(0).Text)
      strprintcon = strprintcon & " วันที่เริ่มเช่า " & mConEffDateFrom
      strprintcon = strprintcon & ","
   End If

   If frmEMSS213.rdbRentType(0).value Then
      strprintcon = strprintcon & " ประเภท ขอเช่า"
   ElseIf frmEMSS213.rdbRentType(1).value Then
      strprintcon = strprintcon & " ประเภท ขอใช้"
   ElseIf frmEMSS213.rdbRentType(2).value Then
      strprintcon = strprintcon & " ประเภท ทั้งหมด"
   
   End If
   
   If Right$(strprintcon, 1) = "," Then strprintcon = Left$(strprintcon, Len(strprintcon) - 1)

   strprintcon = strprintcon & "|"
   Call mvsp.AddTable_MAdj(strFormat, strprintcon, pcol(), "0.97")


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub





