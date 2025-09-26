VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS166"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSS166"
Private Const SCREEN_ID = "EMSS166"
Private Const TITLE_NAME = "สืบค้นความต้องการประจำปี"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"

Private Const COLUMN_FORMAT  As String = "^4|^5|^6|^13|^6|^9|^6|^9|^9|^5|^5|^5|^8|^11;"
Private Const DETAIL_FORMAT  As String = "^4|^5|^6|<13|^6|<9|^6|<9|<9|>5|>5|>5|^8|<11;"

Private Const CONST_COL_COUNT = 14

Private Const CONST_SEQ_NUMBER = 0 '  ลำดับที่
Private Const CONST_BUDGET_YEAR = 1   ' ปีงบประมาณ
Private Const CONST_ORG_CODE = 2  ' รหัสศูนย์เครื่องจักรกล
Private Const CONST_ORG_NAME = 3  ' ชื่อศูนย์เครื่องจักรกล
Private Const CONST_EQ_TYPE_CODE = 4   ' รหัสเครื่องจักรกล
Private Const CONST_EQ_TYPE_NAME = 5  'ชื่อเครื่องจักรกล

Private Const CONST_RENT_GROUP_CODE = 6  'รหัสกลุ่มเครื่องจักรกล
Private Const CONST_RENT_GROUP_NAME = 7   'ชื่อกลุ่มเครื่องจักรกล
Private Const CONST_EQ_DESCRIPTION = 8  'รายละเอียดเครื่องจักรกล
Private Const CONST_ADD_QTY = 9     'จำนวนที่ต้องการ
Private Const CONST_XXXXX = 10 'จำนวนที่เพิ่มเติม

Private Const CONST_REPLACE_QTY = 11 'จำนวนที่ทดแทน
Private Const CONST_DOH_NO = 12     'หมายเลขเครื่องจักรกลที่ทดแทน
Private Const CONST_REQ_PRIORITY_DESC = 13     'ความสำคัญ

Private mCgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private lngTextHeight As Long

Dim mBudgetYear As String
Dim mFromEqTypeCode As String
Dim mFromEqTypeName As String
Dim mToEqTypeCode As String
Dim mToEqTypeName As String
Dim mFromRentGroupCode As String
Dim mFromRentGroupName As String
Dim mToRentGroupCode As String
Dim mToRentGroupName As String
Dim mFromOrgCode As String
Dim mFromOrgName As String
Dim mToOrgCode As String
Dim mToOrgName As String
Dim mReqPriority As String
Dim mOrderBy As String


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
   Dim TextAlign As TextAlignSettings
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
Dim sHead As String

   If Not mblnPrintHeader Then Exit Sub

   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   mVSP.FontName = G_SRH_FONTNAMEHEADER
   mVSP.FontSize = G_SRH_FONTSIZEHEADER
   mVSP.FontBold = G_SRH_FONTBOLDHEADER
   
   sTableHead = "ลำดับที่|ปีงบประมาณ|รหัสศูนย์" & vbCrLf & "เครื่อง" & vbCrLf & "จักรกล|ชื่อศูนย์เครื่องจักรกล|รหัสเครื่อง" & vbCrLf & "จักรกล|ชื่อเครื่องจักรกล|รหัสกลุ่ม" & vbCrLf & "เครื่อง" & vbCrLf & "จักรกล|ชื่อกลุ่มเครื่อง" & vbCrLf & "จักรกล|รายละเอียด" & vbCrLf & "เครื่องจักรกล|จำนวน" & vbCrLf & "ที่" & vbCrLf & "ต้องการ|จำนวน" & vbCrLf & "ที่" & vbCrLf & "เพิ่มเติม|จำนวน" & vbCrLf & "ที่" & vbCrLf & "ทดแทน|หมายเลข" & vbCrLf & "เครื่องจักรกลที่ทดแทน|ความสำคัญ;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())
   
   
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
Dim pCol() As Long
Dim StartY As Long
Dim sDetail As String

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
         strprint = mCgrdArray(i, CONST_SEQ_NUMBER) & "|" & _
                     mCgrdArray(i, CONST_BUDGET_YEAR) & "|" & _
                     mCgrdArray(i, CONST_ORG_CODE) & "|" & _
                     mCgrdArray(i, CONST_ORG_NAME) & "|" & _
                     mCgrdArray(i, CONST_EQ_TYPE_CODE) & "|" & _
                     mCgrdArray(i, CONST_EQ_TYPE_NAME) & "|" & _
                     mCgrdArray(i, CONST_RENT_GROUP_CODE) & "|" & _
                     mCgrdArray(i, CONST_RENT_GROUP_NAME) & "|" & _
                     mCgrdArray(i, CONST_EQ_DESCRIPTION) & "|" & _
                     mCgrdArray(i, CONST_ADD_QTY) & "|" & _
                     mCgrdArray(i, CONST_XXXXX) & "|" & _
                     mCgrdArray(i, CONST_REPLACE_QTY) & "|" & _
                     mCgrdArray(i, CONST_DOH_NO) & "|" & _
                     mCgrdArray(i, CONST_REQ_PRIORITY_DESC)
                     
         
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

   If frmEMSS166.txtBudgetYear.Text <> "" Then
      mBudgetYear = Trim$(frmEMSS166.txtBudgetYear.Text)
      strprintcon = strprintcon & "ปีงบประมาณ : " & mBudgetYear & ","
   End If

   If frmEMSS166.chkFlagShowDohNo = Checked Then
      strprintcon = strprintcon & " แสดงหมายเลขเครื่องจักรกลที่ถูกทดแทน" & ","
   End If

   If frmEMSS166.txtFromEqTypeCode.Text <> "" And frmEMSS166.txtToEqTypeCode.Text <> "" Then
      mFromEqTypeCode = frmEMSS166.txtFromEqTypeCode.Text
      mFromEqTypeName = frmEMSS166.txtFromEqTypeName.Text
      mToEqTypeCode = frmEMSS166.txtToEqTypeCode.Text
      mToEqTypeName = frmEMSS166.txtToEqTypeName.Text
      strprintcon = strprintcon & " รหัสเครื่องจักรกล " & mFromEqTypeCode & " : " & mFromEqTypeName
      strprintcon = strprintcon & " ถึง " & mToEqTypeCode & " : " & mToEqTypeName & ","
   ElseIf frmEMSS166.txtFromEqTypeCode.Text <> "" Then
      mFromEqTypeCode = frmEMSS166.txtFromEqTypeCode.Text
      mFromEqTypeName = frmEMSS166.txtFromEqTypeName.Text
      strprintcon = strprintcon & " รหัสเครื่องจักรกล " & mFromEqTypeCode & " : " & mFromEqTypeName & ","
   End If

   If frmEMSS166.txtFromRentGroupCode.Text <> "" And frmEMSS166.txtToRentGroupCode.Text <> "" Then
      mFromRentGroupCode = frmEMSS166.txtFromRentGroupCode.Text
      mFromRentGroupName = frmEMSS166.txtFromRentGroupName.Text
      mToRentGroupCode = frmEMSS166.txtToRentGroupCode.Text
      mToRentGroupName = frmEMSS166.txtToRentGroupName.Text
      strprintcon = strprintcon & " รหัสกลุ่มเครื่องจักรกล " & mFromRentGroupCode & " : " & mFromRentGroupName
      strprintcon = strprintcon & " ถึง " & mToRentGroupCode & " : " & mToRentGroupName & ","
   ElseIf frmEMSS166.txtFromRentGroupCode.Text <> "" And frmEMSS166.txtToRentGroupCode.Text = "" Then
      mFromRentGroupCode = frmEMSS166.txtFromRentGroupCode.Text
      mFromRentGroupName = frmEMSS166.txtFromRentGroupName.Text
      strprintcon = strprintcon & " รหัสกลุ่มเครื่องจักรกล " & mFromRentGroupCode & " : " & mFromRentGroupName & ","
   End If

   If frmEMSS166.mskFromOrgCode.Text <> gConstOrgFormat And frmEMSS166.mskToOrgCode.Text <> gConstOrgFormat Then
      mFromOrgCode = frmEMSS166.mskFromOrgCode.Text
      mFromOrgName = frmEMSS166.txtFromOrgName.Text
      mToOrgCode = frmEMSS166.mskToOrgCode.Text
      mToOrgName = frmEMSS166.txtToOrgName.Text
      strprintcon = strprintcon & " หน่วยงานต้นสังกัด " & mFromOrgCode & " : " & mFromOrgName
      strprintcon = strprintcon & " ถึง " & mToOrgCode & " : " & mToOrgName & ","
   ElseIf frmEMSS166.mskFromOrgCode.Text <> gConstOrgFormat Then
      mFromOrgCode = frmEMSS166.mskFromOrgCode.Text
      mFromOrgName = frmEMSS166.txtFromOrgName.Text
      strprintcon = strprintcon & " หน่วยงานต้นสังกัด " & mFromOrgCode & " : " & mFromOrgName & ","
   End If

   If Len(Trim$(frmEMSS166.cboReqPriority.Text)) > 0 Then
      mReqPriority = Trim$(frmEMSS166.cboReqPriority.Text)
      strprintcon = strprintcon & " ความสำคัญ " & mReqPriority & ","
   End If

   If Len(Trim$(frmEMSS166.cboOrderBy.Text)) > 0 Then
      mOrderBy = Trim$(frmEMSS166.cboOrderBy.Text)
      strprintcon = strprintcon & " แสดงตาม " & mOrderBy & ","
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

