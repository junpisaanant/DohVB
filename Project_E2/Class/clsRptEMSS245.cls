VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS245"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSS245"
Private Const SCREEN_ID = "EMSS245"
Private Const TITLE_NAME = "สืบค้นข้อมูลหลักบัญชีอัตราค่าเช่าเครื่องจักรกล"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"

Private Const COLUMN_FORMAT  As String = "^2|^2|^2|^3|^2|^4|^4|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|;"
Private Const DETAIL_FORMAT  As String = "^2|^2|^2|^3|^2|<4|<4|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|;"

Private Const CONST_COL_COUNT = 26
Private Const CONST_EFF_DATE = 0           'Enable1
Private Const CONST_RATE_TYPE_NAME = 1           'Enable1
Private Const CONST_EQ_TYPE_CODE = 2       'Enable2
Private Const CONST_RENT_GROUP_CODE = 3    'Enable3
Private Const CONST_RENT_JOB_NAME = 4      'Enable4
Private Const CONST_RENT_TYPE_NAME = 5     'Enable5
Private Const CONST_RATE01_AMT = 6     'Enable6
Private Const CONST_RATE02_AMT = 7     'Enable7
Private Const CONST_RATE03_AMT = 8     'Enable8
Private Const CONST_RATE04_AMT = 9     'Enable9
Private Const CONST_RATE05_AMT = 10     'Enable10
Private Const CONST_RATE06_AMT = 11   'Enable11
Private Const CONST_RATE07_AMT = 12     'Enable12
Private Const CONST_RATE08_AMT = 13     'Enable13
Private Const CONST_RATE09_AMT = 14     'Enable14
Private Const CONST_RATE10_AMT = 15     'Enable15
Private Const CONST_RATE11_AMT = 16     'Enable16
Private Const CONST_RATE12_AMT = 17     'Enable17
Private Const CONST_RATE13_AMT = 18     'Enable18
Private Const CONST_RATE14_AMT = 19     'Enable19
Private Const CONST_RATE15_AMT = 20     'Enable20
Private Const CONST_RATE16_AMT = 21     'Enable21
Private Const CONST_RATE17_AMT = 22     'Enable22
Private Const CONST_RATE18_AMT = 23     'Enable23
Private Const CONST_RATE19_AMT = 24     'Enable24
Private Const CONST_RATE20_AMT = 25     'Enable25

'Private Const CONST_EQ_TYPE_NAME = 8
'Private Const CONST_RENT_GROUP_NAME = 9
'Private Const CONST_RENT_JOB_CODE = 10
'Private Const CONST_RENT_TYPE_CODE = 11

Private mcgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private lngTextHeight As Long
Private flaglastrec As Boolean

Private mEngCode As String
Private mEngName As String
Private mRentGroupCode As String
Private mRentGroupName As String
Private mDateFrom As String
Private mDateTo As String
Private mRentCode As String
Private mRentTypeCode As String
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

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim sHead As String

   sHead = "^3|^5|^4|^4|^4|^4|^4|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|^2|;"

   If Not mblnPrintHeader Then Exit Sub

   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   mVSP.FontName = G_SRH_FONTNAMEHEADER
   mVSP.FontSize = G_SRH_FONTSIZEHEADER
   mVSP.FontBold = G_SRH_FONTBOLDHEADER
   sTableHead = "ลำดับที่|วันที่เริ่มเช่า|ประเภทบัญชี|รหัสกลุ่มเครื่องจักรกล|กลุ่มค่าเช่า|รหัสค่าเช่า|ประเภทค่าเช่า|1|2|3|4|5|6|7|8|9|10|11|12|13|14|15|16|17|18|19|20|;"
   Call mVSP.AddTable(sHead, "", sTableHead, pCol())
   
   mVSP.TableBorder = tbNone
   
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
Dim strprint As String
Dim Row_Num As String
Dim pCol() As Long
Dim StartY As Long
Dim sDetail As String

   sDetail = "^3|^5|^4|^4|^4|<4|<4|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|>2|;"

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
      
      For i = 1 To mcgrdArray.ItemCount
         strprint = CStr(i) & "|" & _
                    mcgrdArray(i, CONST_EFF_DATE) & "|" & _
                    mcgrdArray(i, CONST_RATE_TYPE_NAME) & "|" & _
                    mcgrdArray(i, CONST_EQ_TYPE_CODE) & "|" & _
                    mcgrdArray(i, CONST_RENT_GROUP_CODE) & "|" & _
                    mcgrdArray(i, CONST_RENT_JOB_NAME) & "|" & _
                    mcgrdArray(i, CONST_RENT_TYPE_NAME) & "|" & _
                    mcgrdArray(i, CONST_RATE01_AMT) & "|" & mcgrdArray(i, CONST_RATE02_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE03_AMT) & "|" & mcgrdArray(i, CONST_RATE04_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE05_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE06_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE07_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE08_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE09_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE10_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE11_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE12_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE13_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE14_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE15_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE16_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE17_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE18_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE19_AMT) & "|" & _
                    mcgrdArray(i, CONST_RATE20_AMT) & ""
         
         Call mVSP.AddTable(sDetail, "", strprint, pCol())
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
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.ORG_CODE & "-" & gUser.Org_SubCode & ")"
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
Dim strformat As String

   strformat = "<100|;"
   strprintcon = "เงื่อนไข : "
   
   Dim mBudgetYear As String
   Dim mDateFrom As String
   Dim mDateTo As String
   Dim mEqTypeCodeFrom As String
   Dim mEqTypeNameFrom As String
   Dim mEqTypeCodeTo As String
   Dim mEqTypeNameTo As String
   Dim mRentGroupCodeFrom As String
   Dim mRentGroupNameFrom As String
   Dim mRentGroupCodeTo As String
   Dim mRentGroupNameTo As String
   Dim mRateDoh As String
   Dim mRentType As String
   Dim mMfgYear As String
   Dim mDohNo As String
   
   If Trim$(frmEMSS245.txtBudgetYear.Text) <> "" Then
      mBudgetYear = Trim$(frmEMSS245.txtBudgetYear.Text)
      strprintcon = strprintcon & frmEMSS245.lblBudgetYear.Caption & " : " & mBudgetYear
   End If
   
   If Trim$(frmEMSS245.mskDate(0).Text) <> gConstMskDate And _
      Trim$(frmEMSS245.mskDate(1).Text) <> gConstMskDate Then
      mDateFrom = Trim$(frmEMSS245.mskDate(0).Text)
      mDateTo = Trim$(frmEMSS245.mskDate(1).Text)
      strprintcon = strprintcon & frmEMSS245.lblEffDateFrom.Caption & " : " & mDateFrom & " " & _
                                                        frmEMSS245.lblEffDateTo.Caption & " : " & mDateTo & ", "
   ElseIf Trim$(frmEMSS245.mskDate(0).Text) <> gConstMskDate And _
      Trim$(frmEMSS245.mskDate(1).Text) = gConstMskDate Then
      mDateFrom = Trim$(frmEMSS245.mskDate(0).Text)
      strprintcon = strprintcon & frmEMSS245.lblEffDateFrom.Caption & " : " & mDateFrom & ", "
   End If
   
   If Len(Trim$(frmEMSS245.txtFromEqTypeCode.Text)) > 0 And _
      Len(Trim$(frmEMSS245.txtToEqTypeCode.Text)) > 0 Then
      mEqTypeCodeFrom = Trim$(frmEMSS245.txtFromEqTypeCode.Text)
      mEqTypeNameFrom = Trim$(frmEMSS245.txtFromEqTypeName.Text)
      mEqTypeCodeTo = Trim$(frmEMSS245.txtToEqTypeCode.Text)
      mEqTypeNameTo = Trim$(frmEMSS245.txtToEqTypeName.Text)
      strprintcon = strprintcon & frmEMSS245.lblEqTypeFrom.Caption & " : " & mEqTypeCodeFrom & " " & mEqTypeNameFrom & " " & _
                                                        frmEMSS245.lblEqTypeTo.Caption & " : " & mEqTypeCodeTo & "  " & mEqTypeNameTo & " , "
   ElseIf Len(Trim$(frmEMSS245.txtFromEqTypeCode.Text)) > 0 And _
               Len(Trim$(frmEMSS245.txtToEqTypeCode.Text)) <= 0 Then
      mEqTypeCodeFrom = Trim$(frmEMSS245.txtFromEqTypeCode.Text)
      mEqTypeNameFrom = Trim$(frmEMSS245.txtFromEqTypeName.Text)
      strprintcon = strprintcon & frmEMSS245.lblEqTypeFrom.Caption & " : " & mEqTypeCodeFrom & " " & mEqTypeNameFrom & ", "
   End If
   
   If Len(Trim$(frmEMSS245.txtFromRentGroupCode.Text)) > 0 And _
      Len(Trim$(frmEMSS245.txtToRentGroupCode.Text)) > 0 Then
      mRentGroupCodeFrom = Trim$(frmEMSS245.txtFromRentGroupCode.Text)
      mRentGroupNameFrom = Trim$(frmEMSS245.txtFromRentGroupName.Text)
      mRentGroupCodeTo = Trim$(frmEMSS245.txtToRentGroupCode.Text)
      mRentGroupNameTo = Trim$(frmEMSS245.txtToRentGroupName.Text)
      strprintcon = strprintcon & frmEMSS245.lblFrRentGroup.Caption & " : " & mRentGroupCodeFrom & " " & mRentGroupNameFrom & " " & _
                                                        frmEMSS245.lblToRentGroup.Caption & " : " & mRentGroupCodeTo & " " & mRentGroupNameTo & ", "
   ElseIf Len(Trim$(frmEMSS245.txtFromRentGroupCode.Text)) > 0 And _
               Len(Trim$(frmEMSS245.txtToRentGroupCode.Text)) <= 0 Then
      mRentGroupCodeFrom = Trim$(frmEMSS245.txtFromRentGroupCode.Text)
      mRentGroupNameFrom = Trim$(frmEMSS245.txtFromRentGroupName.Text)
      strprintcon = strprintcon & frmEMSS245.lblFrRentGroup.Caption & " : " & mRentGroupCodeFrom & " " & mRentGroupNameFrom & ", "
   End If
   
   
   If Trim$(frmEMSS245.cboRateDoh.Text) <> "" Then
      mRateDoh = Trim$(frmEMSS245.cboRateDoh.Text)
      strprintcon = strprintcon & frmEMSS245.lblRateDoh.Caption & " : " & mRateDoh & " ,"
   End If
   
   If Trim$(frmEMSS245.cboRentType.Text) <> "" Then
      mRentType = Trim$(frmEMSS245.cboRentType.Text)
      strprintcon = strprintcon & frmEMSS245.lblRentType.Caption & " : " & mRentType & " ,"
   End If
   
   If Trim$(frmEMSS245.txtMfgYear.Text) <> "" Then
      mMfgYear = Trim$(frmEMSS245.txtMfgYear.Text)
      strprintcon = strprintcon & frmEMSS245.lblMfgYear.Caption & " : " & mMfgYear & " ,"
   End If
   
   If Trim$(frmEMSS245.mskDohNo.Text) <> gConstMachineFormat8 And Trim$(frmEMSS245.mskDohNo.Text) <> gConstMachineFormat9 Then
      mDohNo = Trim$(frmEMSS245.mskDohNo.Text)
      strprintcon = strprintcon & frmEMSS245.lblDohNo.Caption & " : " & mDohNo
   End If


   If Right$(strprintcon, 1) = "," Then strprintcon = Left$(strprintcon, Len(strprintcon) - 1)
   strprintcon = strprintcon & "|"
   Call mVSP.AddTable(strformat, "", strprintcon, pCol())
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub























