VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS177"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSS177"
Private Const SCREEN_ID = "EMSS177"
Private Const TITLE_NAME = "บันทึกข้อมูลความต้องการประจำปี"
Private Const TITLE_NAME2 = "งานเงินทุนหมุนเวียน"
Private Const C_ORIENTATION = orLandscape

Private Const CONST_ADJ_Y = 100
Private Const C_HEAD_FILE_FORMAT As String = "<10|^70|>15;"

Private Const COLUMN_FORMAT  As String = "^55|^35|^60|^30|^30|^30|^60|^40;"
Private Const DETAIL_FORMAT  As String = "<55|^35|<60|>30|>30|>30|<60|>40;"

Private Const CONST_COL_COUNT = 8
Private Const CONST_REQ_PRIORITY_DESC = 0 '[n]  ความสำคัญ
Private Const CONST_EQ_TYPE_CODE = 1 '[n]  รหัสเครื่องจักรกล
Private Const CONST_RENT_GROUP_NAME = 2 '[n]  กลุ่มเครื่องจักรกล
Private Const CONST_REQ_QUANTITY = 3 '[n]  จำนวนที่ต้องการ
Private Const CONST_ADD_QUANTITY = 4 '[n]  จำนวนที่เพิ่มเติม
Private Const CONST_REQ_STRUNT = 5 '[n]  จำนวนที่ทดแทน
Private Const CONST_REQ_REMARK = 6 '[n]  เหตุผลที่ต้องการ
Private Const CONST_RENT_PER_YEAR = 7 '[n]  ประมาณการเช่าต่อปี


Private mCgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private lngTextHeight As Long


Dim mReqPriorityDesc As String
Dim mEQTypeCode As String
Dim mRentGroupName As String
Dim mReqQuantity As String
Dim mAddQuantity As String
Dim mReqStrunt As String
Dim mReqRemark As String
Dim mToRentPerYear As String

Dim flaglastrec As Boolean

Private mOverlayY As Double
Private strDate As String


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
      
      Call PrintFooter
      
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
   Dim pcol() As Long
   Dim strprint As String
   With mvsp
   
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
      
      Call modUtil.PrintHeaderGlobal(mvsp, TITLE_NAME & " ปีงบประมาณ " & mParam("BUDGET_YEAR"), Format_Org(gUser.ORG_FULLCODE) & " " & gUser.Org_Name, strDate, , True)
      
      .TableBorder = tbNone
      
      .TextAlign = taRightTop
      .FontName = G_SRH_FONTNAMEPAGEDATE
      .FontSize = G_SRH_FONTSIZEPAGEDATE
      .FontBold = False
      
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
   
   sTableHead = "ความสำคัญ|รหัสเครื่องจักรกล|กลุ่มเครื่องจักรกล|จำนวนที่ต้องการ|จำนวนที่เพิ่มเติม|จำนวนที่ทดแทน|เหตุผลที่ต้องการ|ประมาณการเช่าต่อปี;"
   Call mvsp.AddTable(COLUMN_FORMAT, "", sTableHead, pcol())
   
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
Dim strprint As String
Dim Row_Num As String
Dim pcol() As Long
Dim StartY As Long
Dim txtSugnaHi As Double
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
      
      For i = 1 To mCgrdArray.ItemCount
         Row_Num = i
         
         txtSugnaHi = IIf(i <> mCgrdArray.ItemCount, 0, 950)
         
         strprint = mCgrdArray(i, CONST_REQ_PRIORITY_DESC) & "|" & _
                     mCgrdArray(i, CONST_EQ_TYPE_CODE) & "|" & _
                     mCgrdArray(i, CONST_RENT_GROUP_NAME) & "|" & _
                     mCgrdArray(i, CONST_REQ_QUANTITY) & "|" & _
                     mCgrdArray(i, CONST_ADD_QUANTITY) & "|" & _
                     mCgrdArray(i, CONST_REQ_STRUNT) & "|" & _
                     mCgrdArray(i, CONST_REQ_REMARK) & "|" & _
                     mCgrdArray(i, CONST_RENT_PER_YEAR)
         Call CheckNewPage(mvsp, DETAIL_FORMAT, strprint, 650)
         Call mvsp.AddTable(DETAIL_FORMAT, "", strprint, pcol())
   
      Next i
            
      flaglastrec = True
      Call PrintSignName
      
      .EndDoc
      .TableBorder = tbNone
   
   End With


   Call modUtil.PrintOverlayPageNo(mvsp, , mOverlayY)

   Operate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintSignName()
On Error GoTo ErrHandle
Dim pcol() As Long
Dim strprint As String
Dim strFormat As String
Dim y1 As Double
Dim txtHi As Double
   strFormat = ">7|^2|<1;"
   
   With mvsp
   
      .FontName = G_SRH_FONTNAMEDETAIL
      .FontSize = G_SRH_FONTSIZEDETAIL
      .FontBold = G_SRH_FONTBOLDDETAIL
      .TableBorder = tbNone
      strprint = "ลงชื่อ||PS/FDR;"
      Call .FreeLine
      Call .FreeLine
      Call CalTable(mvsp, pcol(), strFormat, strprint, txtHi)
      Call .AddTable(strFormat, "", strprint, pcol())
      Call DrawDotUnderLine(mvsp, strFormat, 2)
      
      strprint = "(|" & mParam("SIGN_NAME") & "|);"
      Call CalTable(mvsp, pcol(), strFormat, strprint, txtHi)
      Call .AddTable(strFormat, "", strprint, pcol())
      Call DrawDotUnderLine(mvsp, strFormat, 2)
      strprint = "วันที่|" & mParam("SIGN_DATE") & "|;"
      Call CalTable(mvsp, pcol(), strFormat, strprint, txtHi)
      Call .AddTable(strFormat, "", strprint, pcol())
      Call DrawDotUnderLine(mvsp, strFormat, 2)
      


   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSignName")
   Err.Raise gErrhandler.LastErrNo, "PrintSignName", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pcol() As Long
Dim strprint  As String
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
   mvsp.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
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
'Dim strprintcon As String
'Dim pCol() As Long
'Dim strFormat As String
'
'   strFormat = "<100|;"
'   strprintcon = "เงื่อนไข : "
'
'   If frmEMSS177.txtBudgetYear.Text <> "" Then
'
'   End If
'
'   If Len(Trim$(frmEMSS177.txtBudgetYear.Text)) > 0 Then
'      mBudgetYear = Trim$(frmEMSS177.txtBudgetYear.Text)
'      strprintcon = strprintcon & " รุ่น  : " & mBudgetYear & ","
'   End If
'
'   If frmEMSS177.chkFlagShowDohNo = Checked Then
'      strprintcon = strprintcon & " แสดงหมายเลขเครื่องจักรกลที่ถูกทดแทน" & ","
'   End If
'
'   If frmEMSS177.txtFromEqTypeCode.Text <> "" And frmEMSS177.txtToEqTypeCode.Text <> "" Then
'      mFromEqTypeCode = frmEMSS177.txtFromEqTypeCode.Text
'      mFromEqTypeName = frmEMSS177.txtFromEqTypeName.Text
'      mToEqTypeCode = frmEMSS177.txtToEqTypeCode.Text
'      mToEqTypeName = frmEMSS177.txtToEqTypeName.Text
'      strprintcon = strprintcon & " รหัสเครื่องจักรกล " & txtFromEqTypeCode & " : " & txtFromEqTypeName
'      strprintcon = strprintcon & " ถึง " & txtToEqTypeCode & " : " & txtToEqTypeName & ","
'   ElseIf frmEMSS177.txtFromEqTypeCode.Text <> "" And frmEMSS177.txtToEqTypeCode.Text = "" Then
'      mFromEqTypeCode = frmEMSS177.txtFromEqTypeCode.Text
'      mFromEqTypeName = frmEMSS177.txtFromEqTypeName.Text
'      strprintcon = strprintcon & " รหัสเครื่องจักรกล " & mFromEqTypeCode & " : " & mFromEqTypeName & ","
'   End If
'
'
'   If frmEMSS177.txtFromRentGroupCode.Text <> "" And frmEMSS177.txtToRentGroupCode.Text <> "" Then
'      mFromRentGroupCode = frmEMSS177.txtFromRentGroupCode.Text
'      mFromRentGroupName = frmEMSS177.txtFromRentGroupName.Text
'      mToRentGroupCode = frmEMSS177.txtToRentGroupCode.Text
'      mToRentGroupName = frmEMSS177.txtToRentGroupName.Text
'      strprintcon = strprintcon & " รหัสกลุ่มเครื่องจักรกล " & mFromRentGroupCode & " : " & mFromRentGroupName
'      strprintcon = strprintcon & " ถึง " & mToRentGroupCode & " : " & mToRentGroupName & ","
'   ElseIf frmEMSS177.txtFromRentGroupCode.Text <> "" And frmEMSS177.txtToRentGroupCode.Text = "" Then
'      mFromRentGroupCode = frmEMSS177.txtFromRentGroupCode.Text
'      mFromRentGroupName = frmEMSS177.txtFromRentGroupName.Text
'      strprintcon = strprintcon & " รหัสกลุ่มเครื่องจักรกล " & mFromRentGroupCode & " : " & mFromRentGroupName & ","
'   End If
'
'   If frmEMSS177.mskFromOrgCode.Text <> "" And frmEMSS177.mskToOrgCode.Text <> "" Then
'      mFromOrgCode = frmEMSS177.mskFromOrgCode.Text
'      mFromOrgName = frmEMSS177.txtFromOrgName.Text
'      mToOrgCode = frmEMSS177.mskToOrgCode.Text
'      mToOrgName = frmEMSS177.txtToOrgName.Text
'      strprintcon = strprintcon & " หน่วยงานต้นสังกัด " & mFromOrgCode & " : " & mFromOrgName
'      strprintcon = strprintcon & " ถึง " & mToOrgCode & " : " & mToOrgName & ","
'   ElseIf frmEMSS177.txtFromOrgName.Text <> "" And frmEMSS177.txtToOrgName.Text = "" Then
'      mFromOrgCode = frmEMSS177.mskFromOrgCode.Text
'      mFromOrgName = frmEMSS177.txtFromOrgName.Text
'      strprintcon = strprintcon & " หน่วยงานต้นสังกัด " & mFromOrgCode & " : " & mFromOrgName & ","
'   End If
'
'   If Len(Trim$(frmEMSS177.cboReqPriority.Text)) > 0 Then
'      mReqPriority = Trim$(frmEMSS177.cboReqPriority.Text)
'      strprintcon = strprintcon & " ความสำคัญ " & mReqPriority & ","
'   End If
'
'   If Len(Trim$(frmEMSS177.cboOrderBy.Text)) > 0 Then
'      mOrderBy = Trim$(frmEMSS177.cboOrderBy.Text)
'      strprintcon = strprintcon & " แสดงตาม " & mOrderBy & ","
'   End If
'
'   If Right$(strprintcon, 1) = "," Then strprintcon = Left$(strprintcon, Len(strprintcon) - 1)
'   strprintcon = strprintcon & "|"
'   Call mVSP.AddTable(strFormat, "", strprintcon, pCol())

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub

