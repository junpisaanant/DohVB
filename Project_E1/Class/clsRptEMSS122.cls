VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS122"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSS122"
Private Const SCREEN_ID = "EMSS122"
Private Const TITLE_NAME = "สืบค้นราคาเครื่องจักรกลตามรหัสเครื่องจักรกล"
Private Const TITLE_NAME2 = ""
Private Const C_ORIENTATION = orLandscape


Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"

Private Const COLUMN_FORMAT  As String = "^2|^3|^4|^3|^3|^3|^3|^3|^3|^3|^3|^3;"
Private Const DETAIL_FORMAT  As String = "^2|^3|<4|<3|^3|<3|<3|<3|<3|<3|<3|>3;"

Private Const CONST_COL_COUNT = 11
Private Const CONST_ROW = 0
Private Const CONST_DOH_NO = 0
Private Const CONST_ORG_NAME = 1
Private Const CONST_LICENSE_NUM = 2
Private Const CONST_LICENSE_DATE = 3
Private Const CONST_EQ_MAKE_NAME1 = 4
Private Const CONST_EQ_MODEL_NAME1 = 5
Private Const CONST_CHASSIS_NUM = 6
Private Const CONST_EQ_MAKE_NAME2 = 7
Private Const CONST_EQ_MODEL_NAME2 = 8
Private Const CONST_ENGINE_CUR_NUM = 9
Private Const CONST_COST = 10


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
Dim txtMake_id As String
Dim txtMake_name As String
Dim txtModel As String
Dim txtRunning_Num As String
Dim txtYear_Produce As String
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
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strSortItem As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim pCol() As Long
   Dim strprint As String
   
   With mVSP
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
   
      If Not mblnNewPage Then Exit Sub
      
      If Trim$(strDate) = Empty Then
         strDate = GetServerUserDate(True)
      End If
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
      
      
      ' ======= Default Report Head  ================
      mOverlayY = .currentY
      
      Call modUtil.PrintHeaderGlobal(mVSP, TITLE_NAME, "", strDate, , True)
      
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

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String

   If Not mblnPrintHeader Then Exit Sub

   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   mVSP.FontName = G_SRH_FONTNAMEHEADER
   mVSP.FontSize = G_SRH_FONTSIZEHEADER
   mVSP.FontBold = G_SRH_FONTBOLDHEADER
   
   sTableHead = "ลำดับที่|หมายเลขเครื่องจักรกล|หน่วยงาน|หมายเลขทะเบียน|วันที่จดทะเบียน|ยี่ห้อเครื่องจักรกล|รุ่นเครื่องจักรกล|หมายเลขตัวรถ|ยี่ห้อเครื่องยนต์|รุ่นเครื่องยนต์|หมายเลขเครื่องยนต์|ราคา;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())
   
   
   mVSP.TableBorder = tbNone
   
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
      
      For i = 1 To mCgrdArray.ItemCount
         Row_Num = i
         strprint = Row_Num & "|" & _
                     mCgrdArray(i, CONST_DOH_NO) & "|" & _
                     mCgrdArray(i, CONST_ORG_NAME) & "|" & _
                     mCgrdArray(i, CONST_LICENSE_NUM) & "|" & _
                     mCgrdArray(i, CONST_LICENSE_DATE) & "|" & _
                     mCgrdArray(i, CONST_EQ_MAKE_NAME1) & "|" & _
                     mCgrdArray(i, CONST_EQ_MODEL_NAME1) & "|" & _
                     mCgrdArray(i, CONST_CHASSIS_NUM) & "|" & _
                     mCgrdArray(i, CONST_EQ_MAKE_NAME2) & "|" & _
                     mCgrdArray(i, CONST_EQ_MODEL_NAME2) & "|" & _
                     mCgrdArray(i, CONST_ENGINE_CUR_NUM) & "|" & _
                     mCgrdArray(i, CONST_COST)
                     
         
         Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol())
   
      Next i
      flaglastrec = True

      .EndDoc
      .TableBorder = tbNone
   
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
   If frmEMSS122.txtEngId_From.Text <> "" And frmEMSS122.txtEngId_To.Text <> "" Then
      txtEngId_From = frmEMSS122.txtEngId_From.Text
      txtEngName_from = frmEMSS122.txtEngName_from.Text
      txtEngId_To = frmEMSS122.txtEngId_To.Text
      txtEngName_to = frmEMSS122.txtEngName_to.Text
      strprintcon = strprintcon & " รหัสเครื่องจักรกล " & txtEngId_From & " : " & txtEngName_from
      strprintcon = strprintcon & " ถึง " & txtEngId_To & " : " & txtEngName_to & ","
   ElseIf frmEMSS122.txtEngId_From.Text <> "" Then
      txtEngId_From = frmEMSS122.txtEngId_From.Text
      txtEngName_from = frmEMSS122.txtEngName_from.Text
      strprintcon = strprintcon & " รหัสเครื่องจักรกล " & txtEngId_From & " : " & txtEngName_from & ","
   End If

   If frmEMSS122.txtOrgName_From.Text <> "" And frmEMSS122.txtOrgName_To.Text <> "" Then
      mskOrgid_from = frmEMSS122.mskOrgid_from.Text
      txtOrgName_From = frmEMSS122.txtOrgName_From.Text
      mskOrgid_To = frmEMSS122.mskOrgid_To.Text
      txtOrgName_To = frmEMSS122.txtOrgName_To.Text
      strprintcon = strprintcon & " หน่วยงานต้นสังกัด " & mskOrgid_from & " : " & txtOrgName_From
      strprintcon = strprintcon & " ถึง " & mskOrgid_To & " : " & txtOrgName_To & ","
   ElseIf frmEMSS122.txtOrgName_From.Text <> "" Then
      mskOrgid_from = frmEMSS122.mskOrgid_from.Text
      txtOrgName_From = frmEMSS122.txtOrgName_From.Text
      strprintcon = strprintcon & " หน่วยงานต้นสังกัด " & mskOrgid_from & " : " & txtOrgName_From & ","
   End If
   
   If frmEMSS122.txtMake_id.Text <> "" Then
      txtMake_id = frmEMSS122.txtMake_id.Text
      txtMake_name = frmEMSS122.txtMake_name.Text
      strprintcon = strprintcon & " รหัสยี่ห้อ " & txtMake_id & " : " & txtMake_name & ","
   End If
   
   If frmEMSS122.txtModel.Text <> "" Then
      txtModel = frmEMSS122.txtModel.Text
      strprintcon = strprintcon & " รุ่น : " & txtModel & ","
   End If
   
   If frmEMSS122.txtRunning_Num.Text <> "" Then
      txtRunning_Num = frmEMSS122.txtRunning_Num.Text
      strprintcon = strprintcon & " Running Number : " & txtRunning_Num & ","
   End If
   
   If frmEMSS122.txtYear_Produce.Text <> "" Then
      txtYear_Produce = frmEMSS122.txtYear_Produce.Text
      strprintcon = strprintcon & " ปีค.ศ.ที่ผลิต : " & txtYear_Produce & ","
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

