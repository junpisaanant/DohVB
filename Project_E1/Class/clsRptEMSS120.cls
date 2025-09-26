VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS120"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSS120"
Private Const SCREEN_ID = "EMSS120"
Private Const TITLE_NAME = "สืบค้นข้อมูลเครื่องจักรกล"
Private Const TITLE_NAME2 = "งานเงินทุนหมุนเวียน"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"
Private Const COLUMN_FORMAT  As String = "^3|^5|^4|^5|^4|^4|^6|^3|^5|^6|^5|^6|^3|^5|^5|^4|^5|^4|^4|^5|^5;"
Private Const DETAIL_FORMAT  As String = "^3|^5|<4|<5|<4|<4|<6|^3|<5|<6|<5|<6|^3|<5|^5|^4|<5|^4|^4|<5|^5;"

Private Enum CCOL
    C_ORDER_NO = 0
    C_DOH_NO
    C_LICENSE_NUM
    C_CHASSIS_NUM
    C_ENGINE_CUR_NUM
    C_ENGINE_NUM
    C_EQ_MAKE_NAME
    C_EQ_MODEL_NAME
    C_ORG_CODE
    C_ORG_NAME
    C_RENT_ORG_CODE
    C_RENT_ORG_NAME
    C_DISPASAL_DATE
    C_EQ_SET_TYPE_NAME
    C_REPL_DOH_NO
    C_REPL_DOH_YEAR
    C_EQ_STATUS_NAME
    C_EQ_TYPE_CODE
    C_RENTER_CODE
    C_RENTER_NAME
    C_METER
    C_COUNT
End Enum


Private mCgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private lngTextHeight As Long
Dim txtEngId_From As String
Dim txtEngName_from As String
Dim txtEngId_To As String
Dim txtEngName_to As String
Dim mskOrgid_from As String
Dim txtOrgName_From As String
Dim mskOrgid_To As String
Dim txtOrgName_To As String
Dim mskNum_id As String
Dim txtCom As String
Dim txtEngine_num As String
Dim txtRunning_Num As String
Dim txtEng_name_eng As String
Dim txtEngine_cur_num As String
Dim txtModel As String
Dim cboEQ_Status As String
Dim txtYearUse As String
Dim flaglastrec As Boolean

Private mOverlayY As Double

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
   mCgrdArray.init (CCOL.C_COUNT)
   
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
      
      If Trim$(strDate) = Empty Then
         strDate = ModMain.GetServerUserDate(True)
      End If
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
            
      ' ======= Default Report Head  ================
      mOverlayY = .currentY
      
      Call modUtil.PrintHeaderGlobal(mVSP, TITLE_NAME, "", strDate, , True)
      
      .FontBold = False
      .TableBorder = tbNone
      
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

Dim sTmp As String
Dim oFName As String
Dim oFSize As Integer
Dim oIsFBold As Boolean


   sTmp = "^3|^6|^4|^5|^5|^5|^5|^5|^4|^6|^4|^6|^4|^5|^4|^4|^4|^4|^4|^5|^5;"
   If Not mblnPrintHeader Then Exit Sub

   With mVSP
   
        tbdTemp = .TableBorder
        oFName = .FontName
        oFSize = .FontSize
        oIsFBold = .FontBold
        .TableBorder = tbAll
        .FontName = G_SRH_FONTNAMEHEADER
        .FontSize = G_SRH_FONTSIZEHEADER - 1
        .FontBold = G_SRH_FONTBOLDHEADER
        sTableHead = "ลำดับที่|หมายเลขเครื่องจักรกล|หมายเลขทะเบียน|หมายเลขตัวรถ|หมายเลขเครื่องยนต์ที่อยู่ปัจจุบัน|หมายเลขเครื่องยนต์ที่จดทะเบียน|ยี่ห้อเครื่องจักรกล|รุ่นเครื่องจักรกล|รหัสศูนย์ฯ ต้นสังกัด|ศูนย์ฯ ต้นสังกัด|รหัสศูนย์ฯ ผู้ให้เช่า|ศูนย์เครื่องจักรกลผู้ให้เช่า|สถานะ|ชุดเครื่องจักรกล|ทดแทน|ปี ค.ศ. ที่ทดแทน|สถานะเครื่องจักรกล|รหัสเครื่องจักร|รหัสหน่วยงานผู้เช่า|หน่วยงานผู้เช่า|มิเตอร์ล่าสุด;"
        Call .AddTable(sTmp, "", sTableHead, pCol())
        
        .TableBorder = tbNone
        .FontName = oFName
        .FontSize = oFSize
        .FontBold = oIsFBold
   End With
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function Operate(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim Row_Num As String
Dim pCol() As Long
Dim StartY As Long
Dim sStatus As String

Dim sDetail As String
Dim oldFontName As String
Dim oldFontSize As Integer
Dim oldIsFontBold As Boolean

   sDetail = "^3|^6|<4|<5|<5|<5|<5|<5|^4|<6|^4|<6|<4|<5|^4|^4|<4|^4|^4|<5|>5;"
    
   Operate = False
   
   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_SRH_MARGINTOP
      .MarginBottom = G_SRH_MARGINBOTTOM
      .MarginLeft = G_SRH_MARGINLEFT
      .MarginRight = G_SRH_MARGINRIGHT
      flaglastrec = False
      .StartDoc
      
      oldFontName = .FontName
      oldFontSize = .FontSize
      oldIsFontBold = .FontBold
      .FontName = G_SRH_FONTNAMEDETAIL
      .FontSize = G_SRH_FONTSIZEDETAIL - 1
      .FontBold = G_SRH_FONTBOLDDETAIL
      
      
       StartY = mVSP.currentY
       lngTextHeight = mVSP.currentY - StartY   ' เก็บความสูงของ text
      .TableBorder = tbAll
      
      For i = 1 To mCgrdArray.ItemCount
         Row_Num = i
      
             strprint = mCgrdArray(i, CCOL.C_ORDER_NO) & "|" & _
                     mCgrdArray(i, CCOL.C_DOH_NO) & "|" & _
                     mCgrdArray(i, CCOL.C_LICENSE_NUM) & "|" & _
                     mCgrdArray(i, CCOL.C_CHASSIS_NUM) & "|" & _
                     mCgrdArray(i, CCOL.C_ENGINE_CUR_NUM) & "|" & _
                     mCgrdArray(i, CCOL.C_ENGINE_NUM) & "|" & _
                     mCgrdArray(i, CCOL.C_EQ_MAKE_NAME) & "|" & _
                     mCgrdArray(i, CCOL.C_EQ_MODEL_NAME) & "|" & _
                     mCgrdArray(i, CCOL.C_ORG_CODE) & "|" & _
                     mCgrdArray(i, CCOL.C_ORG_NAME) & "|" & _
                     mCgrdArray(i, CCOL.C_RENT_ORG_CODE) & "|" & _
                     mCgrdArray(i, CCOL.C_RENT_ORG_NAME) & "|" & _
                     mCgrdArray(i, CCOL.C_DISPASAL_DATE) & "|" & _
                     mCgrdArray(i, CCOL.C_EQ_SET_TYPE_NAME) & "|" & _
                     mCgrdArray(i, CCOL.C_REPL_DOH_NO) & "|" & _
                     mCgrdArray(i, CCOL.C_REPL_DOH_YEAR) & "|" & _
                     mCgrdArray(i, CCOL.C_EQ_STATUS_NAME) & "|" & _
                     mCgrdArray(i, CCOL.C_EQ_TYPE_CODE) & "|" & _
                     mCgrdArray(i, CCOL.C_RENTER_CODE) & "|" & _
                     mCgrdArray(i, CCOL.C_RENTER_NAME) & "|" & _
                     Format_Number(mCgrdArray(i, CCOL.C_METER), 0)


         Call mVSP.AddTable_MAdj(sDetail, strprint, pCol(), "0|0|0.90|0.90|0.90|0.90|0.80|0|0|0.90|0|0.90|0|0|0|0|0|0|0|0|0")
   
      Next i
      flaglastrec = True

      .EndDoc
      .TableBorder = tbNone
      .FontName = oldFontName
      .FontSize = oldFontSize
      .FontBold = oldIsFontBold
   
   End With

   Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)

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
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.org_code & "-" & gUser.org_subcode & ")"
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
Dim engArray() As String
Dim orgArray() As String
Dim oldFontSize As Integer

   strFormat = "<100|;"
   strprintcon = "เงื่อนไข : "
   
   engArray = frmEMSS120.EngIDArray
   orgArray = frmEMSS120.OrgCodeArray
   
   
   If UBound(engArray) <= 0 Then
        If frmEMSS120.txtEngId_From.Text <> "" And frmEMSS120.txtEngId_To.Text <> "" And frmEMSS120.txtEngId_To.Text <> frmEMSS120.txtEngId_From.Text Then
           txtEngId_From = frmEMSS120.txtEngId_From.Text
           txtEngName_from = frmEMSS120.txtEngName_from.Text
           txtEngId_To = frmEMSS120.txtEngId_To.Text
           txtEngName_to = frmEMSS120.txtEngName_to.Text
           strprintcon = strprintcon & " รหัสเครื่องจักรกล " & txtEngId_From & " " & txtEngName_from
           strprintcon = strprintcon & " ถึง " & txtEngId_To & " " & txtEngName_to & ","
        ElseIf frmEMSS120.txtEngId_From.Text <> "" Then
           txtEngId_From = frmEMSS120.txtEngId_From.Text
           txtEngName_from = frmEMSS120.txtEngName_from.Text
           strprintcon = strprintcon & " รหัสเครื่องจักรกล " & txtEngId_From & " " & txtEngName_from & " ,"
        End If
   Else
        txtEngId_From = Join(engArray, ",")
        strprintcon = strprintcon & " รหัสเครื่องจักรกล " & txtEngId_From & ","
   End If
   
   If UBound(orgArray) <= 0 Then
        If frmEMSS120.txtOrgName_From.Text <> "" And frmEMSS120.txtOrgName_To.Text <> "" And frmEMSS120.txtOrgName_From.Text <> frmEMSS120.txtOrgName_To.Text Then
           mskOrgid_from = frmEMSS120.mskOrgid_from.Text
           txtOrgName_From = frmEMSS120.txtOrgName_From.Text
           mskOrgid_To = frmEMSS120.mskOrgid_To.Text
           txtOrgName_To = frmEMSS120.txtOrgName_To.Text
           strprintcon = strprintcon & " ศูนย์เครื่องจักรกลต้นสังกัด " & mskOrgid_from & " " & txtOrgName_From
           strprintcon = strprintcon & " ถึง " & mskOrgid_To & " " & txtOrgName_To & " ,"
        ElseIf frmEMSS120.txtOrgName_From.Text <> "" Then
           mskOrgid_from = frmEMSS120.mskOrgid_from.Text
           txtOrgName_From = frmEMSS120.txtOrgName_From.Text
           strprintcon = strprintcon & " ศูนย์เครื่องจักรกลต้นสังกัด " & mskOrgid_from & " " & txtOrgName_From & ","
        End If
   Else
        mskOrgid_from = Join(orgArray, ",")
        strprintcon = strprintcon & " ศูนย์เครื่องจักรกลต้นสังกัด " & mskOrgid_from & ","
   End If

   
   If frmEMSS120.mskNum_id <> gConstMachineFormat8 Then
      If frmEMSS120.mskNum_id <> gConstMachineFormat9 Then
         mskNum_id = frmEMSS120.mskNum_id.Text
         strprintcon = strprintcon & " หมายเลขเครื่องจักรกล " & mskNum_id & " ,"
      End If
   End If
   
   If frmEMSS120.txtCom.Text <> "" Then
      txtCom = frmEMSS120.txtCom.Text
      strprintcon = strprintcon & " หมายเลขตัวรถ " & txtCom & " ,"
   End If
   
   If frmEMSS120.txtEngine_num.Text <> "" Then
      txtEngine_num = frmEMSS120.txtEngine_num.Text
      strprintcon = strprintcon & " หมายเลขเครื่องยนต์ที่จดทะเบียน " & txtEngine_num & " ,"
   End If
   
   If frmEMSS120.txtRunning_Num.Text <> "" Then
      txtRunning_Num = frmEMSS120.txtRunning_Num.Text
      strprintcon = strprintcon & " Running Number " & txtRunning_Num & " ,"
   End If
   
   If frmEMSS120.txtEng_name_eng.Text <> "" Then
      txtEng_name_eng = frmEMSS120.txtEng_name_eng.Text
      strprintcon = strprintcon & " หมายเลขทะเบียน " & txtEng_name_eng & " ,"
   End If
   
   If frmEMSS120.txtEngine_cur_num.Text <> "" Then
      txtEngine_cur_num = frmEMSS120.txtEngine_cur_num.Text
      strprintcon = strprintcon & " หมายเลขเครื่องยนต์ที่อยู่ปัจจุบัน " & txtEngine_cur_num & " ,"
   End If
   
   If frmEMSS120.txtModel.Text <> "" Then
      txtModel = frmEMSS120.txtModel.Text
      strprintcon = strprintcon & " รุ่นเครื่องยนต์ " & txtModel & " ,"
   End If
   
   If frmEMSS120.cboEQ_Status.Text <> "" Then
      cboEQ_Status = frmEMSS120.cboEQ_Status.Text
      strprintcon = strprintcon & " สถานะเครื่องจักรกล " & cboEQ_Status & " ,"
   End If
   
   If frmEMSS120.cboStatus.Text <> "" Then
      strprintcon = strprintcon & " สถานะ " & frmEMSS120.cboStatus.Text & " ,"
   End If
   
   If frmEMSS120.txtYearUse.Text <> "" Then
      txtYearUse = frmEMSS120.txtYearUse.Text
      strprintcon = strprintcon & " ปี ค.ศ. " & txtYearUse & " ,"
   End If
   
   
   
   If right$(strprintcon, 1) = "," Then strprintcon = left$(strprintcon, Len(strprintcon) - 1)
   strprintcon = strprintcon & "|"
   
   With mVSP
        oldFontSize = .FontSize
        .FontSize = G_SRH_FONTSIZEHEADER
        
        Call .AddTable(strFormat, "", strprintcon, pCol())
        .FontSize = oldFontSize
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub

